import { formatOrdinalNumber, parseFieldFormatSwitch, type NumberFormat } from '@silurus/ooxml-core';
import type { FlowFragment } from './flow-fragment.js';
import type { LayoutSourceStore } from './layout-source-store.js';
import { deriveRetainedPageBookmarkStarts } from './page-factory.js';
import { referenceResultsOf, type ReferenceResults } from './runtime-state.js';
import { sourceKey } from './source-key.js';
import type { ParagraphLayoutSource } from './text.js';
import type {
  DocumentLayout, LayoutPage, LayoutServices, ParagraphLayout, SourceRef,
} from './types.js';

/**
 * PAGEREF (ECMA-376 Part 1 §17.16.5.45) shows a page of our own layout, so
 * its text is known only after a pass. The parser keeps the stored result of
 * such a field as ordinary runs with the field's result interval
 * (complexFieldBoundaries), or as an `other` field run (w:fldSimple). A
 * computed text replaces the text of those runs just before a paragraph is
 * measured: line breaking, page breaking, paint, search and selection all
 * read the one retained result, and a field without a computed text keeps the
 * stored one.
 *
 * The replaced paragraph is another object than the source paragraph. Every
 * paragraph cache is keyed by that object, so no cached paragraph can hold
 * the text of another page or pass.
 */
interface ReferenceField {
  /** Runs [start, end) hold the stored result. */
  readonly start: number;
  readonly end: number;
  readonly instruction: string;
  /** Identity of the occurrence, for a result that depends on its place. */
  readonly occurrence?: string;
  readonly text: string;
}

const REFERENCE = /^\s*PAGEREF\s/i;

/** Whether a paragraph holds a reference field with a stored result. */
export function hasReferenceField(paragraph: ParagraphLayoutSource): boolean {
  return (paragraph.complexFieldBoundaries !== undefined || paragraph.runs.some((run) => run.type === 'field'))
    && referenceFields(paragraph).length > 0;
}

type Run = ParagraphLayoutSource['runs'][number];

/** Text that is not a tracked deletion (§17.13.5.14, §17.13.5.22). */
function isShownText(run: Run): run is Extract<Run, { type: 'text' }> {
  const kind = (run as { revision?: { kind?: string } | null }).revision?.kind;
  return run.type === 'text' && kind !== 'deletion' && kind !== 'moveFrom';
}

const paragraphFields = new WeakMap<object, readonly ReferenceField[]>();
const NONE: readonly ReferenceField[] = Object.freeze([]);

function referenceFields(paragraph: ParagraphLayoutSource): readonly ReferenceField[] {
  let fields = paragraphFields.get(paragraph);
  if (fields) return fields;
  const found: ReferenceField[] = [];
  const { runs, complexFieldBoundaries: boundaries = [] } = paragraph;
  runs.forEach((run, start) => {
    if (run.type === 'field' && run.fieldType === 'other' && REFERENCE.test(run.instruction)) {
      found.push({ start, end: start + 1, instruction: run.instruction, text: run.fallbackText });
    }
  });
  // Boundary indices count public runs; a placeholder of a missing drawing
  // shifts them (parser-model projection), so such a paragraph keeps its text.
  if (boundaries.length > 0 && !runs.some((run) => run.type === 'unavailableDrawing')) {
    for (const { boundary, instruction, occurrenceKey, runIndex: start } of boundaries) {
      if (boundary !== 'start' || !REFERENCE.test(instruction)) continue;
      const end = boundaries.find((other) => other.boundary === 'end' && other.occurrenceKey === occurrenceKey)?.runIndex;
      const result = runs.slice(start, end ?? start);
      if (!result.some(isShownText) || !result.every((run) => (run.type === 'text' && !run.noteRef && !run.ruby)
        || (run.type === 'break' && run.breakType === 'line'))) continue;
      found.push({
        start, end: end!, instruction, occurrence: occurrenceKey,
        text: result.map((run) => isShownText(run) ? run.text : run.type === 'break' ? ' ' : '').join(''),
      });
    }
  }
  fields = found.length > 0 ? found : NONE;
  paragraphFields.set(paragraph, fields);
  return fields;
}

const variants = new WeakMap<object, Map<string, ParagraphLayoutSource>>();

/** The paragraph with the computed texts of its reference fields; the same
 * object where no text differs from the stored one. */
export function withReferenceResults<P extends ParagraphLayoutSource>(
  paragraph: P,
  services: LayoutServices | undefined,
): P {
  const results = services && referenceResultsOf(services);
  if (!results) return paragraph;
  const changes = referenceFields(paragraph).flatMap((field) => {
    const text = (field.occurrence === undefined ? undefined : results[field.occurrence]) ?? results[field.instruction];
    return text === undefined || text === field.text ? [] : [{ ...field, text }];
  });
  if (changes.length === 0) return paragraph;
  const key = JSON.stringify(changes.map(({ start, text }) => [start, text]));
  let known = variants.get(paragraph);
  if (!known) variants.set(paragraph, known = new Map());
  let variant = known.get(key) as P | undefined;
  if (!variant) {
    const runs = [...paragraph.runs];
    for (const { start, end, text } of changes) {
      // The first run of the stored result takes the text, a deletion stays.
      const first = runs.slice(start, end).find(isShownText);
      for (let index = start; index < end; index += 1) {
        const run = runs[index]!.type === 'break' ? first! : runs[index]!;
        const own = runs[index] === first ? text : '';
        if (run.type === 'field') runs[index] = Object.freeze({ ...run, fallbackText: text });
        else if (isShownText(run)) {
          // The no-break offsets belong to the characters that are replaced.
          const { noBreakRanges: _ranges, ...rest } = run as typeof run & { noBreakRanges?: unknown };
          runs[index] = Object.freeze({ ...rest, text: own }) as typeof run;
        }
      }
    }
    variant = Object.freeze({ ...paragraph, runs: Object.freeze(runs) }) as P;
    known.set(key, variant);
  }
  return variant;
}

/** The paragraphs of a page's body in flow order, those in tables included. */
function* bodyParagraphs(blocks: readonly unknown[]): Generator<ParagraphLayout> {
  for (const block of blocks as readonly FlowFragment[]) {
    if (block.kind === 'paragraph') yield block;
    else if (block.kind === 'table') {
      for (const row of block.rows) {
        for (const cell of row.cells) yield* bodyParagraphs(cell.blocks.map(({ layout }) => layout));
      }
    }
  }
}

/** Passes that may still change a computed text. The texts of a document
 * settle in one or two; the bound only ends an exchange between a text and
 * the page breaks it moves. */
const REFERENCE_PASSES = 6;

/**
 * The texts that follow from the pages of each pass of one pagination.
 *
 * A text wider or taller than the one before can move a page break and with
 * it what the text depends on. Where a set of texts returns after a different
 * one, or after REFERENCE_PASSES, the texts of the last pass stay: they are
 * then an input like any other, and the passes end, the same way each time.
 */
function settlingTexts<T>(compute: (layout: Pick<DocumentLayout, 'pages'>) => T) {
  const seen = new Set<string>();
  let used: T | undefined;
  let last: string | undefined;
  let settled = false;
  let observed: object | undefined;
  return (layout: Pick<DocumentLayout, 'pages'>): T => {
    if (layout === observed || settled) return used!;
    observed = layout;
    const texts = compute(layout);
    const key = JSON.stringify(texts);
    if (key === last) return used!;
    if (seen.has(key) || seen.size >= REFERENCE_PASSES) {
      settled = true;
      return used!;
    }
    seen.add(key);
    last = key;
    return used = Object.freeze(texts);
  };
}

function placedFields(source: LayoutSourceStore | undefined): readonly PlacedReferenceField[] {
  return source?.referenceParagraphs?.flatMap((ref): PlacedReferenceField[] => {
    const paragraph = source.blocks.resolve(ref);
    return paragraph.type !== 'paragraph' ? [] : referenceFields(paragraph)
      .map((field) => ({ ...field, source: ref }));
  }) ?? NONE as readonly PlacedReferenceField[];
}

/** The PAGEREF texts that the pass after a given one uses. The first pass
 * uses the stored texts; the texts are part of the state that pagination
 * converges on. */
export function createPageReferences(source: LayoutSourceStore | undefined): Readonly<{
  next(layout: Pick<DocumentLayout, 'pages'>): ReferenceResults;
  /** Whether the first pass shows a text that is not the one of its page. */
  changed(layout: Pick<DocumentLayout, 'pages'>): boolean;
}> | undefined {
  const fields = placedFields(source);
  if (fields.length === 0) return undefined;
  const next = settlingTexts((layout) => pageReferenceTexts(fields, layout.pages));
  return {
    next,
    changed(layout) {
      const texts = next(layout);
      return fields.some(({ occurrence, instruction, text }) =>
        (texts[occurrence ?? ''] ?? texts[instruction] ?? text) !== text);
    },
  };
}

function pageReferenceTexts(fields: readonly PlacedReferenceField[], pages: readonly LayoutPage[]): Record<string, string> {
  const targets = new Map<string, LayoutPage>();
  // A paragraph does not tell where in it a bookmark starts, and each piece of
  // a paragraph with a page break names it. When the paragraph goes on in
  // another page or column, the page of the bookmark is not known.
  const unknown = new Set<string>();
  const owners = new Map<string, string>();
  for (const page of pages) {
    for (const { name } of deriveRetainedPageBookmarkStarts(page)) {
      const key = name.toLowerCase();
      if (!targets.has(key)) targets.set(key, page);
    }
    for (const { source, continuation, bookmarkStarts } of bodyParagraphs(page.layers.body)) {
      for (const name of bookmarkStarts ?? []) {
        const key = name.toLowerCase();
        const own = sourceKey(source);
        if (continuation?.continuesOnNext || (owners.get(key) ?? own) !== own) unknown.add(key);
        owners.set(key, own);
      }
    }
  }
  // Keys are occurrences or instructions, which start with the field's name.
  // ast-grep-ignore: no-plain-object-string-map
  const texts: Record<string, string> = {};
  let order: ReturnType<typeof bodyOrder> | undefined;
  for (const { instruction, occurrence, source, text } of fields) {
    const name = /^\s*PAGEREF\s+(?:"([^"]*)"|(\S+))/i.exec(instruction);
    const bookmark = (name?.[1] ?? name?.[2])?.toLowerCase();
    // An unknown bookmark keeps the stored result.
    const target = bookmark === undefined || unknown.has(bookmark) ? undefined : targets.get(bookmark);
    if (!target || !isComputedNumber(instruction, text)) continue;
    const { displayNumber, format } = target.pageNumber;
    // §17.16.4.3.1: the field's own `\*` format, else the number format of
    // the section that holds the target (§17.6.12), as PAGE shows it there.
    const number = formatOrdinalNumber(displayNumber, parseFieldFormatSwitch(instruction) ?? format as NumberFormat);
    if (!/\\p(?=\s|\\|$)/i.test(instruction)) {
      texts[instruction] = number;
      continue;
    }
    // `\p` writes words ("above", "below", "on page 5") in the language of
    // the program that made them. Only a stored result in English tells that
    // these words are wanted; any other keeps its text.
    if (occurrence === undefined || !/^\s*(?:above|below|on page \S+)\s*$/i.test(text)) continue;
    order ??= bodyOrder(pages);
    const field = order.paragraphs.get(sourceKey(source));
    const mark = order.bookmarks.get(bookmark!);
    if (!field || !mark) continue;
    texts[occurrence] = field.page !== mark.page ? `on page ${number}`
      : mark.index <= field.index ? 'above' : 'below';
  }
  return texts;
}

/** Whether the field shows a page number that our pages give. A numeric
 * picture (`\#`), a `\*` format outside parseFieldFormatSwitch and a number
 * with its chapter before it (§17.6.12 chapStyle, chapSep), which PAGE does
 * not show here either, keep the stored result. */
function isComputedNumber(instruction: string, stored: string): boolean {
  const formats = Array.from(instruction.matchAll(/\\\*\s*(\S*)/g));
  return !instruction.includes('\\#') && !/^\s*\w+[-.:\u2013\u2014]\w+\s*$/.test(stored)
    && formats.every(([all, name]) => /^(?:MERGE|CHAR)FORMAT$/i.test(name!) || parseFieldFormatSwitch(all) !== null);
}

interface PlacedReferenceField extends ReferenceField {
  readonly source: SourceRef;
}

interface BodyPlace { readonly page: LayoutPage; readonly index: number }

function bodyOrder(pages: readonly LayoutPage[]) {
  const bookmarks = new Map<string, BodyPlace>();
  const paragraphs = new Map<string, BodyPlace>();
  let index = 0;
  for (const page of pages) {
    for (const paragraph of bodyParagraphs(page.layers.body)) {
      const place = { page, index: index += 1 };
      for (const name of paragraph.bookmarkStarts ?? []) {
        if (!bookmarks.has(name.toLowerCase())) bookmarks.set(name.toLowerCase(), place);
      }
      const key = sourceKey(paragraph.source);
      if (!paragraphs.has(key)) paragraphs.set(key, place);
    }
  }
  return { bookmarks, paragraphs };
}
