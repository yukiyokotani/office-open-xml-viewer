import { formatOrdinalNumber, parseFieldFormatSwitch, type NumberFormat } from '@silurus/ooxml-core';
import type { FlowFragment } from './flow-fragment.js';
import type { LayoutSourceStore } from './layout-source-store.js';
import { WORD_STYLEREF_TEXT_UNITS } from './body-pagination-compatibility.js';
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

const REFERENCE = /^\s*(?:PAGEREF|STYLEREF)\s/i;
const STYLE_REFERENCE = /^\s*STYLEREF\s/i;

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

function placedFields(source: LayoutSourceStore | undefined, style: boolean): readonly PlacedReferenceField[] {
  return source?.referenceParagraphs?.flatMap((ref): PlacedReferenceField[] => {
    const paragraph = source.blocks.resolve(ref);
    return paragraph.type !== 'paragraph' ? [] : referenceFields(paragraph)
      .filter((field) => STYLE_REFERENCE.test(field.instruction) === style)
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
  const fields = placedFields(source, false);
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

interface StyleHit {
  /** The paragraph; its first piece where a page break divides it. */
  readonly paragraph: ParagraphLayoutSource;
  readonly runs: ParagraphLayoutSource['runs'];
}

interface StyleQuery {
  readonly instruction: string;
  readonly style: StyleReference;
  /** Switch letters, lower case. */
  readonly switches: string;
  readonly format?: string;
}

/** Type, id and names (`w:name`, then `w:aliases`, after commas) of a style
 * that a STYLEREF field can name (parser: style_references.rs). */
export type StyleReference = readonly [type: string, id: string, names: string];

/**
 * The style that a STYLEREF instruction names (WORD_STYLEREF_RESULT).
 *
 * A program writes a built-in style with its local name in the field but with
 * its English one in the styles part. It makes the style id from the local
 * name without spaces and letters outside ASCII, so that id finds the style of
 * a local name that no style has.
 */
function styleNamed(name: string, styles: readonly StyleReference[]): StyleReference | undefined {
  const wanted = (/^[1-9]$/.test(name) ? `heading ${name}` : name).toLowerCase();
  const id = name.replace(/[^a-z0-9]/gi, '');
  return styles.find(([, , names]) => `,${names},`.toLowerCase().includes(`,${wanted},`))
    ?? styles.find((style) => id !== name && id !== '' && style[1] === id);
}

function styleQuery(instruction: string, styles: readonly StyleReference[]): StyleQuery | undefined {
  const [, quoted, bare, rest = ''] = /^\s*STYLEREF\s+(?:["\u201c]([^"\u201d]*)["\u201d]|([^\s\\]+))(.*)$/is.exec(instruction) ?? [];
  const style = styleNamed((quoted ?? bare ?? '').trim(), styles);
  const format = /\\\*\s*(\w+)/.exec(rest)?.[1]?.toLowerCase();
  const letters = rest.replace(/\\\*\s*\w+/g, '').toLowerCase();
  // Another argument, switch or format is not computed. `\p` shows the text in
  // a header, as without it.
  if (!style || !/^(?:\s*\\[lnprstw])*\s*$/.test(letters)
    || !/^(?:upper|lower|mergeformat|charformat)?$/.test(format ?? '')) return undefined;
  return { instruction, style, switches: letters, ...(format ? { format } : {}) };
}

/**
 * The STYLEREF texts (§17.16.5.59) of the headers and footers of each page:
 * the first paragraph or run of the style on the page (`\l`: the last one),
 * else the last one before the page, else the first one after it. A style
 * without text keeps the stored result. A field in the body keeps its stored
 * result as well.
 */
export function createStyleReferences(source: LayoutSourceStore | undefined): Readonly<{
  next(layout: Pick<DocumentLayout, 'pages'>): readonly ReferenceResults[];
  of(layout: Pick<DocumentLayout, 'pages'>): readonly ReferenceResults[];
}> | undefined {
  if (!source?.styleReferences) return undefined;
  const queries = [...new Set(placedFields(source, true)
    .filter(({ source: { story, storyInstance } }) => /^(?:header|footer)$/.test(story)
      || (story === 'textbox' && /^(?:header|footer):/.test(storyInstance)))
    .map(({ instruction }) => instruction))]
    .flatMap((instruction) => styleQuery(instruction, source.styleReferences!) ?? []);
  if (queries.length === 0) return undefined;
  const of = (layout: Pick<DocumentLayout, 'pages'>) => styleReferenceTexts(queries, source, layout.pages);
  return { of, next: settlingTexts(of) };
}

/** The STYLEREF texts of one page. */
export function storyReferencesOf(
  texts: readonly ReferenceResults[] | undefined,
  pageIndex: number,
): ReferenceResults | undefined {
  return texts?.[Math.min(pageIndex, texts.length - 1)];
}

function styleReferenceTexts(
  queries: readonly StyleQuery[],
  source: LayoutSourceStore,
  pages: readonly LayoutPage[],
): readonly ReferenceResults[] {
  // One entry more than pages, for the pages that notes add behind the body
  // and those that a pass opens anew (storyReferencesOf).
  const texts: Record<string, string>[] = [...pages, 0].map(() => ({}));
  const hits = new Map<StyleReference, StyleHit[][]>(queries.map(({ style }) => [style, texts.map(() => [])]));
  let whole: { paragraph: ParagraphLayoutSource; runs: ParagraphLayoutSource['runs'][number][] } | undefined;
  let piece: ParagraphLayoutSource | undefined;
  pages.forEach((page, index) => {
    for (const layout of bodyParagraphs(page.layers.body)) {
      const paragraph = source.blocks.find(layout.source);
      if (paragraph?.type !== 'paragraph') continue;
      if (paragraph !== piece) {
        if (whole && paragraph.continuesParagraph === true) whole.runs.push(...paragraph.runs);
        else whole = { paragraph, runs: [...paragraph.runs] };
        piece = paragraph;
      }
      for (const [style, byPage] of hits) {
        if (style[0] === 'character') byPage[index]!.push(...characterHits(paragraph, layout, style[1]));
        else if (paragraph.styleId === style[1]) byPage[index]!.push(whole!);
      }
    }
  });
  for (const query of queries) {
    const byPage = hits.get(query.style)!;
    const following = byPage.flat()[0];
    let before: StyleHit | undefined;
    byPage.forEach((own, index) => {
      const hit = (query.switches.includes('l') ? own.at(-1) : own[0]) ?? before ?? following;
      before = own.at(-1) ?? before;
      const text = hit && styleText(hit, query);
      if (text !== undefined) texts[index]![query.instruction] = text;
    });
  }
  return texts;
}

type StyledRun = ParagraphLayoutSource['runs'][number] & Readonly<{ __characterStyleId?: string }>;

interface Owner { readonly sourceRunIndex?: number; readonly sourceRuns?: readonly Owner[] }

/** The stretches of runs in a character style that stand on this page. */
function characterHits(paragraph: ParagraphLayoutSource, layout: ParagraphLayout, id: string): StyleHit[] {
  const styled = (run: StyledRun | undefined) => run?.__characterStyleId === id;
  const runs = paragraph.runs as readonly StyledRun[];
  if (!runs.some(styled)) return [];
  // A placement can hold the text of several runs.
  const shown = new Set((layout.lines as readonly { placements: readonly Owner[] }[]).flatMap(({ placements }) =>
    placements.flatMap((placement) => [placement, ...placement.sourceRuns ?? []].map(({ sourceRunIndex }) => sourceRunIndex))));
  const found: StyleHit[] = [];
  for (let start = 0; start < runs.length; start += 1) {
    if (!styled(runs[start])) continue;
    let end = start;
    let onPage = false;
    for (; styled(runs[end]); end += 1) onPage ||= shown.has(end);
    if (onPage) found.push({ paragraph, runs: runs.slice(start, end) });
    start = end;
  }
  return found;
}

function styleText({ paragraph, runs }: StyleHit, { switches, format }: StyleQuery): string | undefined {
  const text = /[nrstw]/.test(switches) ? styleNumber(paragraph, switches) : runs.map((run) => {
    if (run.type === 'field') return run.fallbackText;
    if (run.type === 'break') return ' ';
    return isShownText(run) && !run.noteRef ? run.text : '';
  }).join('').slice(0, WORD_STYLEREF_TEXT_UNITS);
  return format === 'upper' ? text?.toUpperCase() : format === 'lower' ? text?.toLowerCase() : text;
}

/**
 * The paragraph number that `\n`, `\w`, `\r`, `\t` and `\s` show
 * (WORD_STYLEREF_RESULT). `__referenceNumbers` has the text of each level with
 * the number of level N between the character N and a NUL.
 */
function styleNumber({ numbering }: ParagraphLayoutSource, switches: string): string | undefined {
  if (!numbering) return '0';
  const levels = (numbering as { __referenceNumbers?: readonly string[] }).__referenceNumbers ?? [];
  const digits = /[st]/.test(switches);
  const shown = (level: string) => (digits
    ? level.replace(/([\x01-\x09][^\0]*\0)|\p{L}+/gu, (_all, number: string | undefined) => number ?? '') : level)
    .replace(/[\0-\x08]|\x09(?=[^\0]*\0)/g, '').trim();
  let own = levels.at(-1) ?? '';
  let text = shown(own).replace(/\.+$/, '');
  if (switches.includes('s')) return text.replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}]+$/gu, '') || '0';
  // Before the number stands the one of the nearest level that its text does
  // not include, and so on.
  while (/[rw]/.test(switches) && own) {
    own = levels[(/[\x01-\x09]/.exec(own)?.[0].charCodeAt(0) ?? 1) - 2] ?? '';
    const outer = shown(own);
    text = (/^[\p{L}\p{N}]/u.test(text) ? outer : outer.replace(/\.+$/, '')) + text;
  }
  // A bullet keeps the stored result: its sign belongs to its font.
  return text || undefined;
}
