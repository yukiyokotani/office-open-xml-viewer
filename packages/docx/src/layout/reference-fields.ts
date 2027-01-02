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
 * stored one. So does a locked field (w:fldLock, §17.16.18): it is none of
 * the fields here, since results have the instruction as their key and an
 * equal field that is not locked can stand beside it.
 *
 * The replaced paragraph is another object than the source paragraph. Every
 * paragraph cache is keyed by that object, so no cached paragraph can hold
 * the text of another page or pass.
 */
interface ReferenceField {
  /** Runs [start, end) hold the stored result. */
  readonly start: number;
  readonly end: number;
  /** The run that takes a computed text. */
  readonly first: number;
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
    if (run.type === 'field' && run.fieldType === 'other' && !('locked' in run) && REFERENCE.test(run.instruction)) {
      found.push({ start, end: start + 1, first: start, instruction: run.instruction, text: run.fallbackText });
    }
  });
  // Boundary indices count public runs; a placeholder of a missing drawing
  // shifts them (parser-model projection), so such a paragraph keeps its text.
  if (boundaries.length > 0 && !runs.some((run) => run.type === 'unavailableDrawing')) {
    for (const { boundary, instruction, occurrenceKey, runIndex: start, locked } of boundaries) {
      if (boundary !== 'start' || locked || !REFERENCE.test(instruction)) continue;
      const end = boundaries.find((other) => other.boundary === 'end' && other.occurrenceKey === occurrenceKey)?.runIndex;
      const result = runs.slice(start, end ?? start);
      const first = result.findIndex(isShownText);
      if (first < 0 || !result.every((run) => (run.type === 'text' && !run.noteRef && !run.ruby)
        || (run.type === 'break' && run.breakType === 'line'))) continue;
      found.push({
        start, end: end!, first: start + first, instruction, occurrence: occurrenceKey,
        text: result.map((run) => isShownText(run) ? run.text : run.type === 'break' ? ' ' : '').join(''),
      });
    }
  }
  fields = found.length > 0 ? found : NONE;
  paragraphFields.set(paragraph, fields);
  return fields;
}

function resultOf(field: ReferenceField, results: ReferenceResults): string | undefined {
  return (field.occurrence === undefined ? undefined : results[field.occurrence]) ?? results[field.instruction];
}

/** The texts that `results` give the reference fields of a paragraph, in order;
 * null stands for the stored result. */
export function referenceResultTexts(
  paragraph: ParagraphLayoutSource,
  results: ReferenceResults,
): readonly (string | null)[] {
  return referenceFields(paragraph).map((field) => resultOf(field, results) ?? null);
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
    const text = resultOf(field, results);
    return text === undefined || text === field.text ? [] : [{ ...field, text }];
  });
  if (changes.length === 0) return paragraph;
  const key = JSON.stringify(changes.map(({ start, text }) => [start, text]));
  let known = variants.get(paragraph);
  if (!known) variants.set(paragraph, known = new Map());
  let variant = known.get(key) as P | undefined;
  if (!variant) {
    const runs = paragraph.runs.map((run, index) => {
      const change = changes.find(({ start, end }) => index >= start && index < end);
      // A deletion in the stored result stays.
      if (!change || (run.type === 'text' && !isShownText(run))) return run;
      if (run.type === 'field') return Object.freeze({ ...run, fallbackText: change.text });
      // The no-break offsets belong to the characters that are replaced.
      const { noBreakRanges: _ranges, ...rest } = paragraph.runs[run.type === 'break' ? change.first : index] as
        Extract<Run, { type: 'text' }> & { noBreakRanges?: unknown };
      return Object.freeze({ ...rest, text: index === change.first ? change.text : '' }) as Run;
    });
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
  let used: T;
  let last: string | undefined;
  let observed: object | undefined;
  return (layout: Pick<DocumentLayout, 'pages'>): T => {
    if (layout !== observed) {
      observed = layout;
      const texts = compute(layout);
      const key = JSON.stringify(texts);
      if (key !== last) {
        if (seen.has(key) || seen.size >= REFERENCE_PASSES) compute = () => used;
        else {
          seen.add(last = key);
          used = Object.freeze(texts);
        }
      }
    }
    return used;
  };
}

interface Instruction {
  readonly instruction: string;
  /** The bookmark or the style. */
  readonly name: string;
  /** Switch letters, lower case. */
  readonly switches: string;
  /** Arguments of `\*` that change the text. */
  readonly format: string;
}

/** The parts of an instruction whose switches are all in `letters`; undefined
 * for any other, which keeps its stored result. */
function parsed(instruction: string, letters: string): Instruction | undefined {
  const [, quoted, bare, rest = ''] = /^\s*\w+\s+(?:["\u201c]([^"\u201d]*)["\u201d]|([^\s\\]+))(.*)$/s.exec(instruction) ?? [];
  let format = '';
  const switches = rest.replace(/\\\*\s*(\w+)/g, (_all, name: string) => {
    if (!/^(?:merge|char)format$/i.test(name)) format += name;
    return '';
  }).toLowerCase();
  const name = (quoted ?? bare)?.trim();
  return name && new RegExp(`^(?:\\s*\\\\[${letters}])*\\s*$`).test(switches) ? { instruction, name, switches, format } : undefined;
}

function placedFields(source: LayoutSourceStore | undefined, style: boolean): readonly PlacedReferenceField[] {
  return source?.referenceParagraphs?.flatMap((ref): PlacedReferenceField[] => {
    const paragraph = source.blocks.resolve(ref);
    return paragraph.type !== 'paragraph' ? [] : referenceFields(paragraph)
      .filter((field) => STYLE_REFERENCE.test(field.instruction) === style)
      .map((field) => ({ ...field, source: ref }));
  }) ?? NONE as readonly PlacedReferenceField[];
}

/** The PAGEREF texts that the pass after a given one uses, those that are
 * the stored ones left out. The first pass uses the stored texts; the texts
 * are part of the state that pagination converges on. */
export function createPageReferences(
  source: LayoutSourceStore | undefined,
): ((layout: Pick<DocumentLayout, 'pages'>) => ReferenceResults) | undefined {
  const fields = placedFields(source, false);
  return fields.length > 0 ? settlingTexts((layout) => pageReferenceTexts(fields, source!.bookmarkParagraphs ?? [], layout.pages)) : undefined;
}

interface Place {
  readonly page: LayoutPage;
  /** Place in the flow of the body; absent for another story. */
  readonly index?: number;
  readonly paragraph?: string;
  unknown?: boolean;
}

function comparePaths(a: SourceRef, b: SourceRef): number {
  const at = a.path.findIndex((step, index) => step !== b.path[index]);
  return at < 0 ? a.path.length - b.path.length : a.path[at]! - (b.path[at] ?? -1);
}

/** Bookmarks that no paragraph of the pages names: those between two blocks
 * or rows, and those of a paragraph that is not laid out (a hidden one). They
 * get the place of the next paragraph that is. */
function placeOtherBookmarks(
  bookmarks: Map<string, Place>,
  named: NonNullable<LayoutSourceStore['bookmarkParagraphs']>,
  placed: { source: SourceRef; place: Place }[],
): void {
  const others = named.flatMap(({ source, names }) => names.map((name) => ({ source, key: name.toLowerCase() })))
    .filter(({ key }) => !bookmarks.has(key));
  if (others.length === 0) return;
  // A float can stand before its place in the source.
  placed.sort((a, b) => comparePaths(a.source, b.source));
  let next = 0;
  for (const { source, key } of others) {
    while (next < placed.length && comparePaths(placed[next]!.source, source) < 0) next += 1;
    if (next < placed.length && !bookmarks.has(key)) bookmarks.set(key, placed[next]!.place);
  }
}

function pageReferenceTexts(
  fields: readonly PlacedReferenceField[],
  named: NonNullable<LayoutSourceStore['bookmarkParagraphs']>,
  pages: readonly LayoutPage[],
): Record<string, string> {
  const paragraphs = new Map<string, Place>();
  const placed: { source: SourceRef; place: Place }[] = [];
  const bookmarks = new Map<string, Place>();
  for (const page of pages) {
    for (const { source, continuation, bookmarkStarts } of bodyParagraphs(page.layers.body)) {
      const paragraph = sourceKey(source);
      const place = { page, index: paragraphs.size, paragraph };
      if (!paragraphs.has(paragraph)) {
        paragraphs.set(paragraph, place);
        placed.push({ source, place });
      }
      for (const name of bookmarkStarts ?? []) {
        const key = name.toLowerCase();
        const mark = bookmarks.get(key) ?? { ...place };
        bookmarks.set(key, mark);
        // A paragraph does not tell where in it a bookmark starts, and each
        // piece of a paragraph with a page break names it. When it goes on in
        // another page or column, the page of the bookmark is not known.
        if (continuation?.continuesOnNext || mark.paragraph !== paragraph) mark.unknown = true;
      }
    }
    for (const { name } of deriveRetainedPageBookmarkStarts(page)) {
      if (!bookmarks.has(name.toLowerCase())) bookmarks.set(name.toLowerCase(), { page });
    }
  }
  placeOtherBookmarks(bookmarks, named, placed);
  // Keys are occurrences or instructions, which start with the field's name.
  // ast-grep-ignore: no-plain-object-string-map
  const texts: Record<string, string> = {};
  for (const { instruction, occurrence, source, text } of fields) {
    // A numeric picture (`\#`) is not computed.
    const query = parsed(instruction, 'hp');
    const mark = query && bookmarks.get(query.name.toLowerCase());
    // An unknown bookmark keeps the stored result, and so does a number with
    // its chapter before it (§17.6.12 chapStyle, chapSep), which PAGE does not
    // show here either.
    if (!mark || mark.unknown || /^\s*\w+[-.:\u2013\u2014]\w+\s*$/.test(text)) continue;
    const { displayNumber, format } = mark.page.pageNumber;
    // §17.16.4.3.1: the field's own `\*` format, else the number format of
    // the section that holds the target (§17.6.12), as PAGE shows it there.
    const wanted = query.format ? parseFieldFormatSwitch(`\\* ${query.format}`) : format as NumberFormat;
    if (!wanted) continue;
    let shown = formatOrdinalNumber(displayNumber, wanted);
    let key: string | undefined = instruction;
    if (query.switches.includes('p')) {
      // `\p` writes words ("above", "below", "on page 5") in the language of
      // the program that made them. Only a stored result in English tells that
      // these words are wanted; any other keeps its text.
      const place = paragraphs.get(sourceKey(source));
      if (!place || mark.index === undefined || !/^\s*(?:above|below|on page \S+)\s*$/i.test(text)) continue;
      shown = place.page !== mark.page ? `on page ${shown}` : mark.index <= place.index! ? 'above' : 'below';
      key = occurrence;
    }
    if (key !== undefined && shown !== text) texts[key] = shown;
  }
  return texts;
}

interface PlacedReferenceField extends ReferenceField {
  readonly source: SourceRef;
}

interface StyleHit {
  /** The paragraph; its first piece where a page break divides it. */
  readonly paragraph: ParagraphLayoutSource;
  readonly runs: ParagraphLayoutSource['runs'];
}

interface StyleQuery extends Instruction {
  readonly style: StyleReference;
}

/** Type, id, `w:name` and `w:aliases` (names between commas) of a style that a
 * STYLEREF field can name, one line each in the model (parser:
 * style_references.rs). */
type StyleReference = readonly string[];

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
  return styles.find(([, , ...names]) => `,${names},`.toLowerCase().includes(`,${wanted},`))
    ?? styles.find((style) => id !== name && id !== '' && style[1] === id);
}

function styleQuery(instruction: string, styles: readonly StyleReference[]): StyleQuery | undefined {
  // `\p` shows the text in a header, as without it.
  const query = parsed(instruction, 'lnprstw');
  const style = query && /^(?:upper|lower)?$/i.test(query.format) ? styleNamed(query.name, styles) : undefined;
  return style && { ...query!, style };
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
  const styles = source.styleReferences.map((style) => style.split('\n'));
  const queries = [...new Set(placedFields(source, true)
    .filter(({ source: { story, storyInstance } }) => /^(?:header|footer)/.test(story === 'textbox' ? storyInstance : story))
    .map(({ instruction }) => instruction))]
    .flatMap((instruction) => styleQuery(instruction, styles) ?? []);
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
    return isShownText(run) && !run.noteRef && !('symbolCharacter' in run) ? run.text : '';
  }).join('').slice(0, WORD_STYLEREF_TEXT_UNITS);
  return /^u/i.test(format) ? text?.toUpperCase() : format ? text?.toLowerCase() : text;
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
