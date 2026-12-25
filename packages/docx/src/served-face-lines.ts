import {
  loadNativeRouteSentinels,
  measureFontFaceNormalLines,
  type LocalFontNormalLine,
} from '@silurus/ooxml-core';
import {
  fontFamilyKey,
  parseUnicodeRange,
  releaseFaces,
  retainFace,
  type LoadedFontSources,
} from '@silurus/ooxml-core/internal/font-sources';

/**
 * Measured normal lines of served faces whose tables cannot be read
 * (source-font-metrics.ts uses tables whenever it has them).
 *
 * A WOFF2 file where the engine cannot inflate Brotli, or an inline data: URL
 * face, is registered once more, alone, under a private family
 * (`probeSource`: the same bytes or the same data: URL, so no request). With one face in its family, both the CSS
 * `line-height: normal` strut and the Canvas font box are that face's own, so
 * the measurement (core local-line-metrics.ts) belongs to exactly this face,
 * whatever other subsets its served family has. The private family stays
 * registered in the layout realm: route sentinels judge, per cluster, that it
 * draws the glyphs (native-route-line-metrics.ts), and the declared
 * `unicode-range` limits the metric to the scalars the served family routes
 * to this face.
 *
 * In worker mode the DOM realm measures (a worker has no layout strut) and
 * the worker receives plain numbers; it registers its own private family
 * from the same source for the ownership judgement, while the DOM realm
 * measures.
 *
 * Subsets of one style (`LoadedSourceFace.sharedSubsetMetrics`). A source
 * may guarantee that its `unicode-range` subsets of one served family with
 * equal descriptors keep one font file's vertical metric tables (core
 * FontCssApiSource.sharedSubsetMetricFamilies: the Google Fonts CSS2 API,
 * observed for every subset of its catalog). This applies only when every
 * loaded face of the served family comes from that one source, since the
 * session's private family holds the faces of every source. Their measurements are then equal, so
 * the style is measured once, through the subset whose range holds U+0020
 * (the style's first available font, CSS Fonts 4 §5: the face whose metrics
 * CSS gives the family's normal line), and every loaded subset of the style
 * takes that measurement. A style none of whose loaded subsets holds U+0020
 * is measured per face, as above. Ownership of such a style's clusters is
 * judged on the session's own private family of the served family (the
 * family that paints): a cluster is owned when the face CSS selects for it
 * among the style's subsets draws it, which, for equal geometry and the
 * declared `unicode-range` gate, gives the per-subset judgement's answer, so
 * no subset is registered again to be judged and the measuring probe is
 * released at once.
 *
 * Cost (library resource policy): a probe is a pure function of its source
 * bytes and descriptors in one realm, so one registration (one browser
 * decode) serves every document of the realm holding the same downloaded
 * buffer; every probe of a document is measured in one batch (core measureFontFaceNormalLines), a few layouts in all rather
 * than several per face.
 */

/** The longest a probe registration may take to load: the font-source
 * face-loading ceiling. A probe is optional; one that does not load in time
 * is released and its face keeps the Canvas box. */
export const SERVED_FACE_PROBE_TIMEOUT_MS = 15_000;

/** As the struts of native routes (core native-route-line-metrics.ts): engines
 * round ascent, descent and gap to whole pixels, which at this em are the
 * design units of a 2048-unit face; local-line-metrics halves a clamped em. */
const PROBE_EM_PX = 2048;

/** WordprocessingML tuples: regular/bold × upright/italic. */
export const WML_TUPLES = [
  { weight: 400, style: 'normal' }, { weight: 700, style: 'normal' },
  { weight: 400, style: 'italic' }, { weight: 700, style: 'italic' },
] as const;

export const tupleKey = (weight: number, style: string) => `${weight}:${style}`;

/** One face to measure, identified by its index in the snapshot. */
export interface ServedFaceLineRequest {
  readonly index: number;
  readonly source: string | ArrayBuffer;
  readonly weight: string;
  readonly style: string;
  readonly stretch: string;
  /** Snapshot indices of the subsets of a shared-metric style this face
   * measures for (itself included); absent for a face measured for itself. */
  readonly members?: readonly number[];
}

export interface ServedFaceLineMeasurement {
  readonly index: number;
  /** By {@link tupleKey}; null when unmeasurable. */
  readonly lines: Readonly<Record<string, LocalFontNormalLine | null>>;
}

/** Normal lines of one served face, ready for metric projection. */
export interface ServedFaceLine {
  /** The private family whose clusters the route sentinels judge. */
  readonly ownershipFamily: string;
  readonly lines: Readonly<Record<string, LocalFontNormalLine | null>>;
  /** Application families: the scalars each tuple's subsets declare. */
  readonly ranges?: Readonly<Record<string, readonly Range[]>>;
}

type Range = readonly [number, number];

export function normalizedRanges(ranges: readonly Range[]): [number, number][] {
  const merged: [number, number][] = [];
  for (const [lo, hi] of [...ranges].sort((a, b) => a[0] - b[0])) {
    const last = merged[merged.length - 1];
    if (last && lo <= last[1] + 1) last[1] = Math.max(last[1], hi);
    else merged.push([lo, hi]);
  }
  return merged;
}

export const frozenRanges = (ranges: readonly Range[]) =>
  Object.freeze(normalizedRanges(ranges).map((range) => Object.freeze(range as Range)));

const declaredRanges = (unicodeRange: string) => parseUnicodeRange(unicodeRange) ?? [[0, 0x10ffff] as [number, number]];

const rangesHoldSpace = (ranges: readonly Range[]) => ranges.some(([lo, hi]) => lo <= 0x20 && 0x20 <= hi);

const holdsSpace = (unicodeRange: string) => rangesHoldSpace(declaredRanges(unicodeRange));

/** The faces to measure: each face without tables, except that the loaded
 * subsets of a shared-metric style are measured once, through the last
 * registered of them whose range holds U+0020 (see the module comment). */
export function servedFaceLineRequests(loaded: LoadedFontSources): ServedFaceLineRequest[] {
  const requests: ServedFaceLineRequest[] = [];
  const styles = new Map<string, number[]>();
  const request = (index: number, members?: readonly number[]): ServedFaceLineRequest => {
    const face = loaded.faces[index]!;
    return {
      index, source: face.probeSource!, weight: face.weight, style: face.style, stretch: face.stretch,
      ...(members ? { members } : {}),
    };
  };
  // The painting family judges a style only when every loaded face of the
  // served family is a shared-metric subset of one source: the session's
  // private family holds every source's faces of that served family.
  const sourceOf = new Map<string, number | null>();
  for (const face of loaded.faces) {
    const key = fontFamilyKey(face.family);
    const source = face.sharedSubsetMetrics ? face.sourceIndex : null;
    sourceOf.set(key, sourceOf.has(key) && sourceOf.get(key) !== source ? null : source);
  }
  loaded.faces.forEach((face, index) => {
    if (face.resourceMetrics || face.probeSource === undefined) return;
    if (!face.sharedSubsetMetrics || sourceOf.get(fontFamilyKey(face.family)) == null) {
      requests.push(request(index));
      return;
    }
    const key = [face.sourceIndex, fontFamilyKey(face.family), face.weight, face.style, face.stretch].join('\u0000');
    const members = styles.get(key);
    if (members) members.push(index);
    else styles.set(key, [index]);
  });
  for (const members of styles.values()) {
    const first = [...members].reverse().find((index) => holdsSpace(loaded.faces[index]!.unicodeRange));
    if (first === undefined) requests.push(...members.map((index) => request(index)));
    else requests.push(request(first, Object.freeze(members)));
  }
  return requests.sort((a, b) => a.index - b.index);
}

let probeSerial = 0;

/** Serial of each probe source buffer in this realm (see {@link registerProbe}). */
const probeBuffers = new WeakMap<ArrayBuffer, number>();
let probeBufferSerial = 0;

/** The registration key of a probe: its source and descriptors. A probe is a
 * pure function of its source bytes and descriptors in one realm (its own
 * family holds it alone), so equal keys measure and own exactly alike.
 * Downloaded bytes are one buffer for every session of the realm
 * (core face-download.ts), so documents sharing a face share its probe. An
 * inline data: URL is not shared (no cheap identity). */
function probeKey(request: ServedFaceLineRequest): string | undefined {
  const { source } = request;
  if (typeof source === 'string') return undefined;
  let serial = probeBuffers.get(source);
  if (serial === undefined) { serial = ++probeBufferSerial; probeBuffers.set(source, serial); }
  return `served-face:bytes:${serial}\u0000${request.weight}\u0000${request.style}\u0000${request.stretch}`;
}

/** Register (or join) the probe of `request` in `fontSet`. Each call holds
 * one reference, released with releaseFaces. */
function registerProbe(request: ServedFaceLineRequest, fontSet: FontFaceSet): FontFace {
  const key = probeKey(request);
  return retainFace(key ?? `served-face:${++probeSerial}`, fontSet, () => {
    const created = new FontFace(`__ooxml_served_face_${++probeSerial}`, request.source, {
      weight: request.weight, style: request.style, stretch: request.stretch,
    });
    fontSet.add(created);
    return created;
  }).face;
}

/** One probe per distinct registration key of `requests`, each held once:
 * the probe of every request, by position. */
function registerProbes(requests: readonly ServedFaceLineRequest[], fontSet: FontFaceSet): FontFace[] {
  const byKey = new Map<string, FontFace>();
  return requests.map((request) => {
    const key = probeKey(request);
    const held = key === undefined ? undefined : byKey.get(key);
    if (held) return held;
    const face = registerProbe(request, fontSet);
    if (key !== undefined) byKey.set(key, face);
    return face;
  });
}

/** Whether `face` loads within {@link SERVED_FACE_PROBE_TIMEOUT_MS} and
 * before `signal` aborts. `FontFace.load()` cannot be cancelled: the wait
 * stops, and the caller releases the registration. */
async function loaded(face: FontFace, signal?: AbortSignal): Promise<boolean> {
  if (signal?.aborted) return false;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let onAbort: (() => void) | undefined;
  const stop = new Promise<false>((resolve) => {
    timer = setTimeout(() => resolve(false), SERVED_FACE_PROBE_TIMEOUT_MS);
    onAbort = () => resolve(false);
    signal?.addEventListener('abort', onAbort, { once: true });
  });
  try {
    return await Promise.race([
      face.load().then(() => face.status === 'loaded', () => false),
      stop,
    ]);
  } finally {
    clearTimeout(timer);
    if (onAbort) signal?.removeEventListener('abort', onAbort);
  }
}

type TupleLines = Readonly<Record<string, LocalFontNormalLine | null>>;

function measureLines(requests: Parameters<typeof measureFontFaceNormalLines>[0], owner: Document): (LocalFontNormalLine | null)[] {
  const context = requests.length ? owner.createElement('canvas').getContext('2d') : null;
  return context ? measureFontFaceNormalLines(requests, owner.fonts, context, PROBE_EM_PX, owner) : [];
}

/** Every WordprocessingML tuple of each face, measured in one batch (core
 * measureFontFaceNormalLines: at most a few layouts for the whole list).
 * Every document measures its own probes, even a probe it shares: a
 * measurement describes the page as it is now (a hidden body measures
 * nothing), so another document's earlier answer never stands in for it. */
function measureTuples(faces: readonly FontFace[], owner: Document): TupleLines[] {
  const distinct = [...new Set(faces)];
  const measured = measureLines(distinct.flatMap((face) => WML_TUPLES.map(({ weight, style }) => ({ face, weight, style }))), owner);
  const byFace = new Map<FontFace, TupleLines>();
  distinct.forEach((face, index) => {
    const lines: Record<string, LocalFontNormalLine | null> = Object.create(null);
    WML_TUPLES.forEach(({ weight, style }, tuple) => {
      lines[tupleKey(weight, style)] = measured[index * WML_TUPLES.length + tuple] ?? null;
    });
    byFace.set(face, lines);
  });
  return faces.map((face) => byFace.get(face)!);
}

/** DOM realm, worker mode: measure each request with a transient private
 * registration (released before returning). */
export async function measureServedFaceLines(
  requests: readonly ServedFaceLineRequest[],
  signal?: AbortSignal,
): Promise<ServedFaceLineMeasurement[]> {
  const owner = typeof document === 'undefined' ? null : document;
  if (!owner?.body) return requests.map(({ index }) => ({ index, lines: {} }));
  const faces = registerProbes(requests, owner.fonts);
  try {
    const ready = await Promise.all(faces.map((face) => loaded(face, signal)));
    const measured = measureTuples(faces.filter((_, position) => ready[position]), owner);
    let next = 0;
    return requests.map((request, position) => ({ index: request.index, lines: ready[position] ? measured[next++]! : {} }));
  } finally {
    // After the caller has posted the answer: removing hundreds of faces from
    // the set is not on the worker's path.
    setTimeout(() => releaseFaces(new Set(faces)), 0);
  }
}

/** Measured lines for one document's layout realm. */
export interface PreparedServedFaceLines {
  /** By snapshot face index. */
  readonly faceLines: ReadonlyMap<number, ServedFaceLine>;
  /** Application-registered faces, by family key (fontFamilyKey). */
  readonly familyLines: ReadonlyMap<string, ServedFaceLine>;
}

export const NO_SERVED_FACE_LINES: PreparedServedFaceLines = Object.freeze({
  faceLines: new Map(), familyLines: new Map(),
});

/**
 * Layout realm: register each face's private family (kept until the document
 * is destroyed, released through `faces`), load the route sentinels, and pair
 * the private families with measurements: measured here when this realm has
 * the DOM (main mode), else the DOM realm's `measured` answer (worker mode).
 * `families` limits application-registered faces to the document's families.
 * Each probe load is bounded ({@link SERVED_FACE_PROBE_TIMEOUT_MS}); a probe
 * that does not load is released at once, and once `signal` aborts every
 * registration made here is released and the wait ends with no lines.
 */
export async function prepareServedFaceLines(
  sources: LoadedFontSources | undefined,
  fontSet: FontFaceSet | null,
  families: readonly string[],
  measured?: readonly ServedFaceLineMeasurement[] | PromiseLike<readonly ServedFaceLineMeasurement[]>,
  signal?: AbortSignal,
): Promise<PreparedServedFaceLines & { faces: FontFace[] }> {
  const requests = sources ? servedFaceLineRequests(sources) : [];
  const owner = typeof document !== 'undefined' && document.body && document.fonts === fontSet ? document : null;
  // Application faces are measured only where they live: the DOM realm.
  const appFaces = owner ? appRegisteredFaces(fontSet, families) : [];
  if (!fontSet || (requests.length === 0 && appFaces.length === 0)) return { ...NO_SERVED_FACE_LINES, faces: [] };
  if (signal?.aborted) return { ...NO_SERVED_FACE_LINES, faces: [] };
  const sentinels = await loadNativeRouteSentinels(fontSet);
  if (!sentinels) return { ...NO_SERVED_FACE_LINES, faces: [] };
  const faces: FontFace[] = [...sentinels];
  if (signal?.aborted) {
    releaseFaces(faces);
    return { ...NO_SERVED_FACE_LINES, faces: [] };
  }
  const faceLines = new Map<number, ServedFaceLine>();
  const familyLines = new Map<string, ServedFaceLine>();
  // Probes: every face measured here (main mode), and every face judged on
  // its own probe (not a shared-metric style). All are registered before any
  // load is awaited; the loaded ones are measured together in one batch.
  const probed = requests.filter((request) => owner || !request.members);
  const probes = registerProbes(probed, fontSet);
  const ready = await Promise.all(probes.map((face) => loaded(face, signal)));
  const probeOf = new Map<ServedFaceLineRequest, FontFace>();
  probed.forEach((request, position) => { if (ready[position]) probeOf.set(request, probes[position]!); });
  // Kept for the document: the loaded probes of faces judged on their own.
  const kept = new Set(probed.flatMap((request) => !request.members && probeOf.has(request) ? [probeOf.get(request)!] : []));
  faces.push(...kept);
  const measurable = requests.filter((request) => probeOf.has(request) || (!owner && request.members));
  // Worker mode: the DOM realm measures while this realm registers and
  // loads its own probes.
  const answered = owner || signal?.aborted ? undefined : await measured;
  const byIndex = new Map(answered?.map((measurement) => [measurement.index, measurement.lines]));
  const measurements: (TupleLines | undefined)[] = owner && !signal?.aborted
    ? measureTuples(measurable.map((request) => probeOf.get(request)!), owner)
    : measurable.map((request) => byIndex.get(request.index));
  // A shared-metric style's measuring probe is not needed once measured.
  releaseFaces(new Set(probes.filter((face) => !kept.has(face))));
  measurable.forEach((request, position) => {
    const lines = measurements[position];
    if (!lines) return;
    if (!request.members) {
      faceLines.set(request.index, { ownershipFamily: probeOf.get(request)!.family, lines });
      return;
    }
    // The session's private family of the served family paints the style.
    const alias = sources?.families.get(fontFamilyKey(sources.faces[request.index]!.family));
    if (alias) for (const member of request.members) faceLines.set(member, { ownershipFamily: alias, lines });
  });
  if (signal?.aborted) {
    releaseFaces(faces);
    return { ...NO_SERVED_FACE_LINES, faces: [] };
  }
  // FontFaces the application registered for an authored family (`css`
  // inventory) cannot be registered alone (their sources are not readable):
  // they are measured under their own family (appRegisteredFaces).
  // A line once measured belongs to the face file and stays with the tuple's
  // record; a page that cannot measure (a hidden body) leaves none there.
  const unmeasured = appFaces.filter(({ record }) => !record.line);
  if (unmeasured.length > 0) {
    measureLines(unmeasured, owner!).forEach((line, position) => { if (line) unmeasured[position]!.record.line = line; });
  }
  for (const { face, weight, style, record } of appFaces) {
    const family = unquoted(face.family);
    const known = familyLines.get(fontFamilyKey(family));
    const tuple = tupleKey(weight, style);
    familyLines.set(fontFamilyKey(family), {
      ownershipFamily: family,
      lines: { ...known?.lines, [tuple]: record.line ?? null },
      ranges: { ...known?.ranges, [tuple]: record.ranges },
    });
  }
  if (faceLines.size === 0 && familyLines.size === 0) {
    releaseFaces(faces);
    return { ...NO_SERVED_FACE_LINES, faces: [] };
  }
  return { faceLines, familyLines, faces };
}

const unquoted = (family: string) => family.trim().replace(/^(['"])(.*)\1$/, '$2');

/** One WordprocessingML tuple of an application-registered family, with a
 * loaded face of it that holds U+0020. */
export interface AppFaceTuple {
  readonly face: FontFace;
  readonly weight: number;
  readonly style: string;
  readonly record: AppTupleRecord;
}

/** What the documents of a page share about one tuple of a family. */
interface AppTupleRecord {
  /** All its FontFaces with their declared ranges and metric overrides: a
   * page that changes the family gets a new record. */
  readonly faces: readonly FontFace[];
  readonly declared: string;
  /** Those that hold U+0020. */
  readonly space: readonly FontFace[];
  /** The scalars all its subsets declare, loaded or not: the route sentinels
   * judge which of them the family draws. */
  readonly ranges: readonly Range[];
  line?: LocalFontNormalLine;
}

const appTupleRecords = new WeakMap<FontFace, Map<string, AppTupleRecord>>();

function appTupleRecord(faces: readonly FontFace[], tuple: string): AppTupleRecord {
  const values = faces.map((face) => face.unicodeRange);
  // A loaded face takes new values of these as well, and measures by them.
  const declared = JSON.stringify(faces.map((face) => [face.unicodeRange, face.ascentOverride, face.descentOverride,
    face.lineGapOverride, (face as { sizeAdjust?: string }).sizeAdjust]));
  let records = appTupleRecords.get(faces[0]!);
  if (!records) appTupleRecords.set(faces[0]!, records = new Map());
  const known = records.get(tuple);
  if (known?.declared === declared && known.faces.length === faces.length
    && known.faces.every((face, index) => face === faces[index])) return known;
  const ranges = values.map(declaredRanges);
  const record: AppTupleRecord = {
    faces, declared,
    space: faces.filter((_, index) => rangesHoldSpace(ranges[index]!)),
    ranges: frozenRanges(ranges.flat()),
  };
  records.set(tuple, record);
  return record;
}

/**
 * The tuples of `families` whose normal line the application's own FontFaces
 * decide. A family may be split into `unicode-range` subsets. For the family's
 * first available font (CSS Fonts 4 §5) the engine takes the subset that holds
 * U+0020, and both the CSS normal line and the Canvas font box are that
 * face's, whatever subset draws the text. So the measurement names the face
 * whose Canvas box already sizes every line of the family, and adds the line
 * gap and the document's line class to it.
 *
 * A tuple counts only when faces of exactly this weight and style hold U+0020
 * and all of them are loaded: otherwise another family, another weight or a
 * fallback would be measured, or the measurement would start a download. The
 * tuple then keeps the Canvas box. The answer does not depend on the order in
 * which the faces were registered or loaded. Font sources register under
 * private families (core source-session.ts), so a face declaring a document
 * family is always the application's own.
 */
export function appRegisteredFaces(
  fontSet: FontFaceSet | null,
  families: readonly string[],
): AppFaceTuple[] {
  if (!fontSet || typeof fontSet[Symbol.iterator] !== 'function') return [];
  const wanted = new Set(families.map(fontFamilyKey));
  const tuples = new Map<string, { weight: number; style: string; faces: FontFace[] }>();
  for (const face of fontSet) {
    const key = fontFamilyKey(unquoted(face.family));
    if (!wanted.has(key)) continue;
    const faceStyle = face.style.trim().toLowerCase();
    const faceWeight = face.weight;
    for (const { weight, style } of WML_TUPLES) {
      if (faceStyle !== style || !fontFaceWeightCovers(faceWeight, weight)) continue;
      const id = `${key}\u0000${tupleKey(weight, style)}`;
      const tuple = tuples.get(id);
      if (tuple) tuple.faces.push(face);
      else tuples.set(id, { weight, style, faces: [face] });
    }
  }
  return [...tuples.values()].flatMap(({ weight, style, faces }) => {
    const record = appTupleRecord(faces, tupleKey(weight, style));
    const [face] = record.space;
    return face && record.space.every(({ status }) => status === 'loaded') ? [{ face, weight, style, record }] : [];
  });
}

/** A CSS font-weight descriptor (`normal`, `bold`, a number or a range)
 * covers a WordprocessingML weight. */
export function fontFaceWeightCovers(descriptor: string, weight: number): boolean {
  const normalized = descriptor.trim().toLowerCase();
  if (normalized === 'normal') return weight === 400;
  if (normalized === 'bold') return weight === 700;
  const range = /^(\d+)(?:\s+(\d+))?$/u.exec(normalized);
  if (!range) return false;
  return Number(range[1]) <= weight && weight <= Number(range[2] ?? range[1]);
}
