/**
 * Reuse of paragraph measurements by the next document of the same realm
 * (#2529). Shaping text and breaking lines is most of a load, and a reload of
 * an edited document measures the same paragraphs again. A paragraph acquired
 * by one document is kept here, by content, for the next one.
 *
 * **The key is complete by construction.** A kept result is found by the exact
 * text of everything its acquisition may read, never by a digest:
 *
 * - the paragraph itself (its resolved formatting, numbering and runs);
 * - every property of the acquisition options, of the layout context and of
 *   the measurement environment. They are walked, not listed: a property added
 *   later enters the key without a change here. The few that are left out are
 *   named in the tables below, each with the reason it cannot matter;
 * - the text services, by their fingerprint: the font routes, measured line
 *   metrics, installed families and substitutions. An embedded font is part of
 *   it by the SHA-256 of its bytes, which is its family name
 *   (embedded-fonts.ts).
 *
 * A value the walk cannot write down (a function, a class instance, a cycle, a
 * property it does not see) makes the paragraph ineligible, as does anything
 * {@link eligible} declines.
 *
 * **What the realm adds** (above all `@font-face` rules and script-registered
 * faces of the page) is identified by {@link RealmState}. It is read when the
 * services are made and once in every turn the cache is used, because it can
 * only change between two turns. When it changed, the session neither reads
 * nor writes any more: the document's own text service may already mix both
 * states.
 *
 * **What is kept** is plain data only: the broken lines, and the complete result
 * of a paragraph whose lines depend on its position or, while there is room, of
 * any. Nothing of a document stays reachable from it.
 *
 * **When.** The document's own load does none of this work. It notes what it
 * measured ({@link ReloadParagraphSession.record}); keys are written and results
 * kept when the realm is idle after it, or when the next document starts. A
 * lookup writes a paragraph's key only when that content is kept.
 *
 * **Lifetime.** Entries live while the document that used them last lives, and
 * {@link RETENTION_MS} longer, whatever other documents are open. Documents of
 * one realm share the cache. It holds at most {@link MAX_RETAINED_BYTES}
 * (estimated), half of it from one document; see {@link makeRoom}. A
 * worker realm has its own, which ends with the worker. What a document noted
 * and has not kept yet comes on top: no more than its own paragraph cache holds
 * while it lives, and nothing once it is destroyed and another document has
 * taken the thread (see {@link ReloadParagraphSession.settleAfter}).
 */
import { getBidiEngineLifecycleToken } from '@silurus/ooxml-core/internal/bidi-line';
import type { EstablishedKinsokuFields, ParagraphLayoutContext } from '../layout-context.js';
import type { TextLayoutService } from './text.js';
import type { MeasuredParagraph } from '../paragraph-measure.js';
import type { ParagraphAcquisitionInput } from './text.js';
import type { AcquiredParagraphResult } from './paragraph.js';
import type { ParagraphAcquisitionOptions } from './paragraph-acquisition-options.js';
import { isEngineOwnedServiceComponent } from './plain-data.js';

/** Estimated bytes kept in one realm. */
export const MAX_RETAINED_BYTES = 32 * 1024 * 1024;
/** The most one document adds. Of a long document it is the first pages: they
 * are what its next load paints first, and more would save a small part of the
 * rest. Also the room up to which complete results are kept beside the lines
 * they repeat: lines alone save most of the work in half the memory. */
const MAX_DOCUMENT_BYTES = MAX_RETAINED_BYTES / 2;
/** How long entries outlive the document that used them last: the time an
 * idle worker waits for the next document (core recycling-pool.ts). */
export const RETENTION_MS = 30_000;
/** Part of it that long shared facts (service fingerprints, metric tables),
 * kept once and named by a number, may take. */
const MAX_FACT_BYTES = MAX_RETAINED_BYTES / 4;
/** Variants kept per paragraph content: equal paragraphs of one document, or
 * one paragraph under two contexts. */
const MAX_VARIANTS = 8;

interface Variant {
  bytes: number;
  value: unknown;
}

interface ParagraphRecord {
  /** Session that last used it. */
  session: number;
  bytes: number;
  readonly variants: Map<string, Variant>;
}

const records = new Map<string, ParagraphRecord>();
const facts = new Map<string, number>();
/** Shorthands measured at the reference em, by service fact (see
 * {@link ReloadParagraphSession.noteReferenceFont}), known before a result
 * that depends on them is kept, and counted with the facts. A set is replaced,
 * never changed: a session has adopted the very set it knows. */
const referenceFonts = new Map<number, ReadonlySet<string>>();
let retainedBytes = 0;
let factBytes = 0;
let factSerial = 0;
let sessionSerial = 0;
/** Sessions not released: any of them may know facts by their numbers. */
let live = 0;

function clear(): void {
  records.clear();
  facts.clear();
  referenceFonts.clear();
  retainedBytes = 0;
  factBytes = 0;
}

/** A document ended, `destroy()`ed or dropped without it. Its entries wait for
 * the next load, but no longer because another document stays open. Takes the
 * number, so that no timer keeps the session. */
function retire(serial: number): void {
  live--;
  later(() => {
    // Nothing of it may be kept after this: no timer would drop it again.
    for (const session of openSessions) if (session.serial === serial) session.discardNoted();
    for (const [content, record] of records) if (record.session === serial) drop(content, record);
    if (live === 0 && records.size === 0) clear();
  }, RETENTION_MS);
}

const abandoned = new FinalizationRegistry<number>(retire);

/** Numbers are never used twice, so one made before a {@link clear} cannot
 * stand for another fact after it. */
function factNumber(value: string): number {
  let number = facts.get(value);
  if (number === undefined) {
    const bytes = stringBytes(value);
    if (factBytes + bytes > MAX_FACT_BYTES) clear();
    number = ++factSerial;
    facts.set(value, number);
    factBytes += bytes;
    retainedBytes += bytes;
  }
  return number;
}

function keepReferenceFonts(services: number, fonts: ReadonlySet<string>): void {
  let added = [...fonts].filter((font) => !referenceFonts.get(services)?.has(font));
  if (added.length === 0) return;
  const bytesOf = (): number => added.reduce((sum, font) => sum + 8 + stringBytes(font), 0);
  if (factBytes + bytesOf() > MAX_FACT_BYTES) {
    clear();
    added = [...fonts];
  }
  referenceFonts.set(services, new Set([...referenceFonts.get(services) ?? [], ...added]));
  factBytes += bytesOf();
  retainedBytes += bytesOf();
}

function drop(content: string, record: ParagraphRecord): void {
  records.delete(content);
  retainedBytes -= record.bytes;
}

/** Drops the paragraphs unused for longest. A paragraph this session used is
 * never dropped for another of the same session: a document larger than the
 * cache keeps its first part instead of evicting it all in turn. */
function makeRoom(bytes: number, session: number): boolean {
  while (retainedBytes + bytes > MAX_RETAINED_BYTES) {
    const oldest = records.entries().next();
    if (oldest.done || oldest.value[1].session >= session) return false;
    drop(oldest.value[0], oldest.value[1]);
  }
  return true;
}

/** A value the walk cannot write down or keep. */
class UnkeyableValue extends Error {}

const MAX_PLAIN_DEPTH = 32;
const plainPrototypes: readonly unknown[] = [Object.prototype, null];

/** The exact text of plain data, sets and maps. `parents`: the objects being
 * written, which a cycle would enter again. */
function spell(value: unknown, parents: object[] = []): string {
  switch (typeof value) {
    case 'string': return JSON.stringify(value);
    case 'number': return Object.is(value, -0) ? '-0' : String(value);
    case 'boolean': case 'undefined': return String(value);
    case 'object': break;
    default: throw new UnkeyableValue();
  }
  if (value === null) return 'null';
  if (parents.includes(value)) throw new UnkeyableValue();
  parents.push(value);
  let text: string;
  if (Array.isArray(value)) text = `[${value.map((item) => spell(item, parents)).join()}]`;
  // By its tag, which the read-only views of a set have too: the kinsoku tables
  // of a document's sealed settings (layout-source-store.ts).
  else if ((value as Partial<Set<unknown>>)[Symbol.toStringTag] === 'Set') {
    text = `S${spell([...value as Set<unknown>], parents)}`;
  }
  else if (value instanceof Map) text = `M${spell([...value], parents)}`;
  else if (!plainPrototypes.includes(Object.getPrototypeOf(value))) throw new UnkeyableValue();
  else {
    const keys = Object.keys(value);
    // Never two values as one because the walk does not see where they differ.
    // A symbol only brands what the engine made (text.ts snapshotFontMetrics).
    if (Object.getOwnPropertyNames(value).length !== keys.length) throw new UnkeyableValue();
    text = '{';
    for (const key of keys) {
      const item = (value as Record<string, unknown>)[key];
      if (item !== undefined) text += `${JSON.stringify(key)}:${spell(item, parents)},`;
    }
    text += '}';
  }
  parents.pop();
  return text;
}

/** Heap bytes of a string: one per character, or two if any needs them. */
function stringBytes(text: string): number {
  return /[^\u0000-\u00ff]/.test(text) ? 2 * text.length : text.length;
}

/** Estimated heap bytes of plain data, with slots of 8 bytes (Chromium's take
 * 4); throws on anything else, which could keep the document that made it
 * alive. What the parts of one value share counts once (`seen`; equal strings
 * are nearly always one), what two kept values share twice. */
function plainBytes(value: unknown, seen = new Set<unknown>(), depth = 0): number {
  switch (typeof value) {
    case 'string': case 'object': break;
    // In the slot of its parent.
    case 'number': case 'boolean': case 'undefined': return 0;
    default: throw new UnkeyableValue();
  }
  if (value === null || seen.has(value)) return 0;
  seen.add(value);
  if (typeof value === 'string') return stringBytes(value);
  if (depth > MAX_PLAIN_DEPTH) throw new UnkeyableValue();
  let bytes = 24;
  if (Array.isArray(value)) {
    for (const item of value) bytes += 8 + plainBytes(item, seen, depth + 1);
    return bytes;
  }
  if (!plainPrototypes.includes(Object.getPrototypeOf(value))) throw new UnkeyableValue();
  for (const key in value) bytes += 8 + plainBytes((value as Record<string, unknown>)[key], seen, depth + 1);
  return bytes;
}

let objectSerial = 0;
const objectNumbers = new WeakMap<object, number>();

function objectNumber(value: object): number {
  let number = objectNumbers.get(value);
  if (number === undefined) objectNumbers.set(value, number = ++objectSerial);
  return number;
}

/** What the realm, not the document, contributes to a measurement: the
 * ambient language and raster scale of its canvases, the bidi provider, and
 * the faces the page itself registered. */
class RealmState {
  private readonly ambient: readonly unknown[];
  private readonly faces: FontFace[] = [];
  private readonly statuses: FontFaceLoadStatus[] = [];

  constructor(private readonly fonts: FontFaceSet, private readonly readAmbient: () => readonly unknown[]) {
    this.ambient = this.ambientNow();
    fonts.forEach((face) => {
      if (isPrivateFace(face)) return;
      this.faces.push(face);
      this.statuses.push(face.status);
    });
  }

  /** Asked once per turn, also of a page with a thousand faces: it compares
   * identities and load states only. */
  unchanged(): boolean {
    let index = 0;
    let same = true;
    this.fonts.forEach((face) => {
      if (!same || (face === this.faces[index] && face.status === this.statuses[index])) {
        index++;
        return;
      }
      same = isPrivateFace(face);
    });
    if (!same || index !== this.faces.length) return false;
    const ambient = this.ambientNow();
    return this.ambient.every((fact, at) => Object.is(fact, ambient[at]));
  }

  private ambientNow(): readonly unknown[] {
    return [...this.readAmbient(), objectNumber(getBidiEngineLifecycleToken())];
  }

  /** The exact text of the state. Reading every descriptor of a thousand
   * faces takes some milliseconds, so a document does it when it opens, and
   * again before it reuses or keeps something: results measured while a script rewrote
   * a descriptor must not be kept under either state. */
  text(): string {
    return spell([this.ambient, this.faces.map((face) => [objectNumber(face), face.status, face.family,
      face.weight, face.style, face.stretch, face.unicodeRange, (face as { sizeAdjust?: string }).sizeAdjust, face.featureSettings, face.variationSettings,
      face.ascentOverride, face.descentOverride, face.lineGapOverride])]);
  }
}

/** The library's own private families are no part of the realm's state: a
 * route names them, and their names stand for their bytes (embedded fonts,
 * sentinels) or for one document (served fonts, whose documents get no
 * session). */
function isPrivateFace(face: FontFace): boolean {
  return /^["']?(?:__ooxml_|ooxml-)/.test(face.family);
}

/** Quiet time after the last measurement before results are kept, and the
 * longest stretch of that work in one task. */
const SETTLE_MS = 250;
const SLICE_MS = 4;
/** The most of it done at once for the next document, which may be the same
 * one reloaded before the realm was idle. The rest stays noted while the
 * document that measured it lives. */
const HANDOVER_MS = 50;
/** Lines and placements noted per paragraph, as in the document's own cache. */
const MAX_NOTED = 2;

/** One measured paragraph, not yet kept. */
interface Note {
  readonly paragraph: ParagraphAcquisitionInput;
  readonly options: ParagraphAcquisitionOptions;
  readonly dependsOnPosition: boolean;
  readonly handle: ReloadParagraphHandle | undefined;
  readonly lines?: MeasuredParagraph;
  readonly placed?: AcquiredParagraphResult;
}

const openSessions = new Set<ReloadParagraphSession>();

/** A timer that does not keep a Node process alive. */
function later(callback: () => void, delayMs: number): ReturnType<typeof setTimeout> {
  const timer: unknown = setTimeout(callback, delayMs);
  // A number in a browser.
  if (typeof timer === 'object' && timer !== null && 'unref' in timer && typeof timer.unref === 'function') timer.unref();
  return timer as ReturnType<typeof setTimeout>;
}

interface ReloadParagraphHandle {
  /** The complete result at this exact placement. */
  readonly placed: string;
  /** The broken lines, wherever the paragraph starts; absent where breaking
   * depends on the position. */
  readonly lines: string | undefined;
  readonly content: string;
}

export interface ReloadParagraphSessionOptions {
  readonly text: TextLayoutService;
  readonly measureContext: object;
  readonly fonts: FontFaceSet;
  /** Facts of the display and the page that a canvas measures with. */
  readonly ambient: () => readonly unknown[];
  /** Every service-level input that is not in the text fingerprint. */
  readonly serviceFacts: unknown;
  /** Decides again, in this document, whether a shorthand is measured at the
   * reference em. */
  readonly usesReferenceEm: (font: string) => boolean;
}

/** Lookups and notes of every document of the realm: while one of them is
 * being laid out, no other keeps its results. A document that takes no part in
 * the cache is not seen; it shares its thread with the short tasks of others. */
let activity = 0;

export class ReloadParagraphSession {
  readonly serial = ++sessionSerial;
  /** Estimated bytes it added to the cache. */
  private added = 0;
  private readonly realm: RealmState;
  private readonly realmText: string;
  /** Nothing was measured since the state of the realm was compared in full. */
  private realmCompared = false;
  /** The same, for lookups: good for one turn. */
  private readableNow = false;
  private servicesFact: number | undefined;
  /** The cache once had no room left for this document, or the document has
   * added its share. It adds nothing more: what is in use fills the cache, and
   * trying on would evict in turn. */
  private full = false;
  private readonly factNumbers = new WeakMap<object, number>();
  private contents = new WeakMap<object, string>();
  private usable = true;
  private released = false;
  private checked = false;
  private readonly notedLines = new Map<ParagraphAcquisitionInput, Note[]>();
  private readonly notedPlacements = new Map<ParagraphAcquisitionInput, Note[]>();
  private settling: ReturnType<typeof setTimeout> | undefined;
  private readonly fonts = new Set<string>();
  private adoptedFonts: ReadonlySet<string> | undefined;

  constructor(private readonly options: ReloadParagraphSessionOptions) {
    const deadline = performance.now() + HANDOVER_MS;
    for (const session of openSessions) {
      // This document notes what it measures again itself.
      if (!session.keepNoted(deadline) && session.released) session.discardNoted();
    }
    this.realm = new RealmState(options.fonts, options.ambient);
    this.realmText = this.realm.text();
    live++;
    abandoned.register(this, this.serial, this);
  }

  private services(): number {
    return this.servicesFact ??= factNumber(
      spell([this.options.text.fingerprint, this.options.serviceFacts, this.realmText]));
  }

  /** A shorthand this document measures at the reference em. */
  noteReferenceFont(font: string): void {
    this.fonts.add(font);
  }

  /** Retained paint asks the document's own planner whether a shorthand was
   * measured at the reference em (core reference-advances.ts). A reused
   * paragraph measures nothing, so the decision is made here for every
   * shorthand that kept results of these services may depend on. Only those
   * that do use the reference em are noted: an undecided one paints at its own
   * size. False when this document decides otherwise. */
  private adoptReferenceFonts(): boolean {
    const fonts = referenceFonts.get(this.services());
    if (!fonts || fonts === this.adoptedFonts) return true;
    this.adoptedFonts = fonts;
    for (const font of fonts) if (!this.options.usesReferenceEm(font)) return this.usable = false;
    return true;
  }

  /** The document is destroyed; {@link RETENTION_MS} starts. */
  release(): void {
    if (this.released) return;
    this.released = true;
    abandoned.unregister(this);
    retire(this.serial);
  }

  discardNoted(): void {
    clearTimeout(this.settling);
    this.settling = undefined;
    this.notedLines.clear();
    this.notedPlacements.clear();
    // Written for the notes; the cache has its own of what it kept.
    this.contents = new WeakMap();
    openSessions.delete(this);
  }

  /** What another document measured for the same paragraph: the complete
   * result, or its lines. */
  find(
    paragraph: ParagraphAcquisitionInput,
    options: ParagraphAcquisitionOptions,
    dependsOnPosition: boolean,
  ): Readonly<{ handle: ReloadParagraphHandle; placed?: AcquiredParagraphResult; lines?: MeasuredParagraph }> | undefined {
    activity++;
    if (records.size === 0 || !this.current() || !eligible(paragraph, options)) return undefined;
    const content = this.content(paragraph);
    if (content === undefined || !records.has(content)) return undefined;
    const handle = this.handle(paragraph, options, dependsOnPosition);
    if (!handle) return undefined;
    const placed = this.get(handle, handle.placed) as AcquiredParagraphResult | undefined;
    const lines = placed || !handle.lines ? undefined
      : this.get(handle, handle.lines) as MeasuredParagraph | undefined;
    if ((placed || lines) && !(this.readable() && this.adoptReferenceFonts())) return undefined;
    if (placed) return { handle, placed };
    return lines ? { handle, lines: withTextService(lines, this.options.text) } : { handle };
  }

  /** Notes a measurement this document made. `lines` only where they were
   * broken here and do not depend on the position. */
  record(
    paragraph: ParagraphAcquisitionInput,
    options: ParagraphAcquisitionOptions,
    dependsOnPosition: boolean,
    known: ReloadParagraphHandle | undefined,
    lines: MeasuredParagraph | undefined,
    placed: AcquiredParagraphResult,
  ): void {
    if (this.released || this.full || !this.current() || !eligible(paragraph, options)) return;
    activity++;
    const shared = { paragraph, options, dependsOnPosition, handle: known };
    if (lines) this.note(this.notedLines, { ...shared, lines });
    this.note(this.notedPlacements, { ...shared, placed });
    this.realmCompared = false;
    openSessions.add(this);
    this.settling ??= this.settleAfter(SETTLE_MS);
  }

  private note(noted: Map<ParagraphAcquisitionInput, Note[]>, note: Note): void {
    const notes = noted.get(note.paragraph);
    if (!notes) noted.set(note.paragraph, [note]);
    else if (notes.push(note) > MAX_NOTED) notes.shift();
  }

  /** Keeps the notes in short tasks once no document measured anything
   * for a while. A destroyed document does not wait for another one: its notes
   * would be all that still holds its results. */
  private settleAfter(delayMs: number): ReturnType<typeof setTimeout> {
    const count = activity;
    return later(() => {
      const quiet = count === activity;
      if (!quiet && this.released) return this.discardNoted();
      const done = quiet && this.keepNoted(performance.now() + SLICE_MS);
      this.settling = done ? undefined : this.settleAfter(quiet ? 0 : SETTLE_MS);
    }, delayMs);
  }

  /** Keeps what was noted, lines first: they are worth the most. Returns
   * whether nothing is left at `deadline`. */
  private keepNoted(deadline: number): boolean {
    const usable = this.current() && (this.realmCompared ||= this.sameRealm());
    const keep = (note: Note): void => {
      if (!usable || this.full) return;
      const handle = note.handle ?? this.handle(note.paragraph, note.options, note.dependsOnPosition);
      if (!handle) return;
      if (note.lines && handle.lines) this.set(handle, handle.lines, withTextService(note.lines, undefined));
      if (note.placed && !(handle.lines && retainedBytes > MAX_DOCUMENT_BYTES)) this.set(handle, handle.placed, withoutSegments(note.placed));
    };
    try {
      for (const noted of [this.notedLines, this.notedPlacements]) {
        for (const [paragraph, notes] of noted) {
          if (performance.now() > deadline) return false;
          noted.delete(paragraph);
          notes.forEach(keep);
        }
      }
    } catch {
      // Keeping is optional, and this may run inside another document's load.
      this.usable = false;
    }
    this.discardNoted();
    return true;
  }

  /** Undefined where the paragraph's key cannot be proven complete. */
  private handle(
    paragraph: ParagraphAcquisitionInput,
    options: ParagraphAcquisitionOptions,
    dependsOnPosition: boolean,
  ): ReloadParagraphHandle | undefined {
    if (options.environment.layoutServices?.text !== this.options.text
      || options.measurer.context !== this.options.measureContext) return undefined;
    const content = this.content(paragraph);
    if (content === undefined) return undefined;
    try {
      const shared = `${this.services()};${this.environmentKey(paragraph, options)}${this.contextKey(options.context)}`;
      let placed = 'P', lines = 'L';
      const item = (key: string, value: unknown) => {
        const text = `${key}:${spell(value)},`;
        placed += text;
        if (!PLACEMENT_ONLY.has(key)) lines += text;
      };
      for (const [key, value] of Object.entries(options)) {
        if (value === undefined || KEYED_APART.has(key) || DRAWING_CAPABILITIES.has(key)) continue;
        if (key === 'placement') for (const [name, part] of Object.entries(options.placement)) item(name, part);
        else if (key === 'source') {
          item('source', options.source);
          // The path only names the paragraph; its depth tells a nested one.
          lines += `${spell([options.source.story, options.source.storyInstance, options.source.path.length])},`;
        } else {
          item(key, value);
          // Being in a table cell admits rules; the cell's box only places.
          if (key === 'anchorCellBounds') lines += 'cell,';
        }
      }
      return {
        placed: placed + shared,
        lines: dependsOnPosition ? undefined : lines + shared,
        content,
      };
    } catch (error) {
      if (error instanceof UnkeyableValue) return undefined;
      throw error;
    }
  }

  private get(handle: ReloadParagraphHandle, key: string): unknown {
    const record = records.get(handle.content);
    const variant = record?.variants.get(key);
    if (variant) this.touch(handle.content, record!);
    return variant?.value;
  }

  private touch(content: string, record: ParagraphRecord): void {
    record.session = this.serial;
    records.delete(content);
    records.set(content, record);
  }

  private set(handle: ReloadParagraphHandle, key: string, value: object): void {
    // The key is complete, so nothing drops the fonts again before the result.
    keepReferenceFonts(this.services(), this.fonts);
    let record = records.get(handle.content);
    if (record?.variants.has(key)) return;
    let bytes = stringBytes(key) + (record ? 0 : stringBytes(handle.content));
    try {
      bytes += plainBytes(value);
    } catch (error) {
      if (error instanceof UnkeyableValue) return;
      throw error;
    }
    if (record) this.touch(handle.content, record);
    if (this.added + bytes > MAX_DOCUMENT_BYTES || !makeRoom(bytes, this.serial)) {
      this.full = true;
      return;
    }
    this.added += bytes;
    if (!record) records.set(handle.content, record = { session: this.serial, bytes: 0, variants: new Map() });
    record.variants.set(key, { bytes, value });
    record.bytes += bytes;
    retainedBytes += bytes;
    if (record.variants.size > MAX_VARIANTS) {
      const keys = [...record.variants.keys()];
      const dropped = keys.find((kept) => kept.startsWith('P')) ?? keys[0]!;
      const { bytes: freed } = record.variants.get(dropped)!;
      record.variants.delete(dropped);
      record.bytes -= freed;
      retainedBytes -= freed;
      this.added -= freed;
    }
  }

  /** Asked only where a complete key was found, so a document that reuses
   * nothing never pays for this comparison. */
  private readable(): boolean {
    return this.readableNow ||= this.sameRealm();
  }

  private sameRealm(): boolean {
    return this.usable = this.realm.text() === this.realmText;
  }

  private current(): boolean {
    if (this.usable && !this.checked) {
      this.usable = this.realm.unchanged();
      // The microtask runs before the event loop takes another task, and
      // nothing but another task (or later microtask) can change the faces.
      this.checked = true;
      queueMicrotask(() => { this.checked = this.readableNow = false; });
    }
    return this.usable;
  }

  /** Paragraphs come from the document's sealed source (layout-source-store.ts),
   * so the text of one object never changes. Undefined where it has none. */
  private content(paragraph: ParagraphAcquisitionInput): string | undefined {
    let text = this.contents.get(paragraph);
    if (text === undefined) {
      try {
        text = spell(paragraph);
      } catch {
        return undefined;
      }
      if (Object.isFrozen(paragraph)) this.contents.set(paragraph, text);
    }
    return text;
  }

  private fact(value: object): number {
    let number = this.factNumbers.get(value);
    if (number === undefined) this.factNumbers.set(value, number = factNumber(spell(value)));
    return number;
  }

  private contextKey(context: ParagraphLayoutContext | EstablishedKinsokuFields): string {
    let text = '{';
    for (const [key, value] of Object.entries(context)) {
      if (value === undefined) continue;
      // Made for every paragraph, of rules the document shares.
      text += `${key}:${key === 'established' ? this.contextKey(value as EstablishedKinsokuFields)
        : SHARED_FACTS.has(key) ? this.fact(value) : spell(value)},`;
    }
    return `${text}}`;
  }

  private environmentKey(paragraph: ParagraphAcquisitionInput, options: ParagraphAcquisitionOptions): string {
    // As in the document's own key (paragraphAcquisitionKey): page fields
    // reach the measurement of an eligible paragraph only through a field
    // run, and the note numbers only through a note reference mark.
    const fields = paragraph.runs.some((run) => run.type === 'field');
    const notes = paragraph.runs.some((run) => run.type === 'text' && run.noteRef !== undefined);
    let text = `${this.fact(options.measurer.fontFamilyClasses)}{`;
    for (const [key, value] of Object.entries(options.environment)) {
      if (value === undefined) continue;
      if (PAGE_FACTS.has(key) && !fields) continue;
      if (NOTE_FACTS.has(key) && !notes) continue;
      // Covered by the text fingerprint and the service facts.
      if (key === 'layoutServices' || key === 'verticalGlyphMeasurement') continue;
      text += `${key}:${key === 'engineIssued' ? 'true'
        : key === 'noteNumbering' ? this.noteNumberingKey(value as NoteNumbering)
          : SHARED_FACTS.has(key) ? this.fact(value as object) : spell(value)},`;
    }
    return `${text}}`;
  }

  /** Every note story has a numbering of its own around the one map of all
   * notes' formats, which is therefore known by its own number. */
  private noteNumberingKey({ formats, ...own }: NoteNumbering): string {
    return `${formats ? this.fact(formats) : ''}${spell(own)}`;
  }
}

type NoteNumbering = NonNullable<ParagraphAcquisitionOptions['environment']['noteNumbering']>;
type MeasuredSegment = MeasuredParagraph['lines'][number]['layout']['segments'][number];

/** The same lines with another text service. A measured segment carries the
 * service that shaped it, which holds its document's canvas and fonts, and a
 * tab the function that lays out a character of its run, which only the line
 * breaker calls. They are the capabilities kept lines may have had
 * ({@link plainBytes}). */
function withTextService(measured: MeasuredParagraph, service: TextLayoutService | undefined): MeasuredParagraph {
  const bind = (segment: MeasuredSegment): MeasuredSegment => {
    if ('text' in segment && segment.textShapeRequest) return Object.freeze({ ...segment, textLayoutService: service });
    if (!('isTab' in segment) || !segment.runCharacter) return segment;
    const { runCharacter: _runCharacter, ...tab } = segment;
    return Object.freeze(tab);
  };
  return Object.freeze({
    ...measured,
    lines: Object.freeze(measured.lines.map((line) => Object.freeze({
      ...line,
      layout: Object.freeze({
        ...line.layout,
        // Runtime-immutable behind the mutable type, as in the document's own cache.
        segments: Object.freeze(line.layout.segments.map(bind)) as MeasuredSegment[],
      }),
    }))),
  });
}

/** Callers read no measured segment of a complete result. */
function withoutSegments(result: AcquiredParagraphResult): AcquiredParagraphResult {
  return Object.freeze({
    ...result,
    measured: Object.freeze({
      ...result.measured,
      lines: Object.freeze(result.measured.lines.map((line) => {
        const { segments: _segments, ...layout } = line.layout;
        return Object.freeze({ ...line, layout: Object.freeze(layout) });
      })),
    }),
  });
}

const PAGE_FACTS = new Set(['pageIndex', 'totalPages', 'displayPageNumber', 'pageNumberFormat', 'currentDateMs']);
const NOTE_FACTS = new Set(['noteNumbers', 'noteNumbering', 'noteReferenceNumber']);
/** Large values the paragraphs of a document share, kept as numbers. */
const SHARED_FACTS = new Set(['noteNumbers', 'compat', 'resolvedLocalFonts',
  'kinsoku', 'lineEdgeRules', 'documentKinsoku']);
/** Read apart from the walk over the options. */
const KEYED_APART = new Set(['environment', 'context', 'measurer']);
/** Live objects and functions handed over for the paragraph's own drawings and
 * text boxes; an eligible paragraph has none, and no result repeats them. */
const DRAWING_CAPABILITIES = new Set(['uprightTables', 'anchorReflowMoves', 'acquireCompleteStory']);
/** Options that place or decorate lines already broken: those the document's
 * own line key leaves out too (see lineBreakingDependsOnPosition). The complete
 * result may repeat them, so its key has them all. */
const PLACEMENT_ONLY = new Set(['id', 'source', 'flowDomainId', 'startYPt', 'maximumYPt', 'suppressSpaceBefore',
  'containerShading', 'paragraphBorderEdges', 'trailingExtentPt', 'sourceRangeStart',
  'anchorFrames', 'pageOpeningMargins', 'storyAnchorFrames', 'storyAnchorMarginBottomPt', 'anchorCellBounds', 'anchorCellContentHeightPt',
  'anchorCellSplitRow', 'anchorCollisions', 'carriedNoteMarginBottomPt', 'hostFlowPageTranslationPt',
  'headerWrapBand',
  'hostPageFrames', 'anchorLineExemptions', 'frozenAnchorFrames', 'pinnedAnchorFrames',
  'paragraphAnchorReferenceDeltaPt', 'deferredAnchorOccurrenceIds', 'hostAnchorLiftsPt']);

const TEXT_RUNS = new Set(['text', 'field', 'break', 'ptab']);

/**
 * Whether everything the acquisition reads is in the key. Declined:
 * - runs other than text, fields, breaks and tabs, and picture bullets: images,
 *   math, drawings and text boxes read document-wide resources, and a drawing
 *   acts on its page. Such a paragraph costs a measurement, never a neighbour's
 *   result;
 * - text beside a float, whose wrap oracle is a live object of the page;
 * - the tracked-changes view, whose author colours depend on the order of
 *   first appearance in the document;
 * - vertical text, whose glyph choice may live in the document's own font
 *   aliases.
 */
function eligible(paragraph: ParagraphAcquisitionInput, options: ParagraphAcquisitionOptions): boolean {
  const environment = options.environment;
  return options.placement.wrap === undefined && options.exclusions.length === 0
    && !options.uprightTableWrapExclusions
    && environment.showTrackedChanges !== true && !environment.verticalCJK && !environment.verticalFrameLines
    && !paragraph.carriedAnchorRuns?.length
    && paragraph.numbering?.picBulletImagePath == null
    && paragraph.runs.every((run) => TEXT_RUNS.has(run.type));
}

const sessions = new WeakMap<TextLayoutService, ReloadParagraphSession>();

/** Opens the realm's cache to the documents whose services own `options.text`. */
export function attachReloadParagraphSession(options: ReloadParagraphSessionOptions): ReloadParagraphSession | undefined {
  if (!isEngineOwnedServiceComponent(options.text)) return undefined;
  const session = new ReloadParagraphSession(options);
  sessions.set(options.text, session);
  return session;
}

export function reloadParagraphSessionOf(text: TextLayoutService | undefined): ReloadParagraphSession | undefined {
  return text && sessions.get(text);
}

/** What the realm keeps, for tests. */
export function reloadParagraphCacheUsage(): Readonly<{ paragraphs: number; bytes: number }> {
  return { paragraphs: records.size, bytes: retainedBytes };
}
