import { revisionIsOmitted } from '../layout/revision-visibility.js';
import { graphemeClusterOffsets, hasStrongRtl, isSymbolFontFamily } from '@silurus/ooxml-core';
import { canvasLanguageTag, type ParagraphLayoutRun, type ParagraphTextBearingRun } from '../layout/text.js';
import type { LineLayoutEnvironment } from './model.js';
import { resolveFieldText } from './text-runs.js';
import type { FieldRun } from '../types.js';
import type { RunTypographyAcquisitionInput, TypographyValueInput } from '../layout/typography-input.js';
import { hasCursiveJoining } from '../character-spacing.js';

export interface TextSequenceSource {
  readonly runIndex: number;
  /** UTF-16 offsets in the complete displayed sequence. */
  readonly start: number;
  readonly end: number;
}
export interface TextSequence {
  readonly run: Extract<ParagraphTextBearingRun, { type: 'text' }>;
  readonly sources: readonly TextSequenceSource[];
  readonly optionalHyphens: readonly Readonly<{
    offset: number;
    runIndex: number;
    run: Extract<ParagraphTextBearingRun, { type: 'text' }>;
  }>[];
}

function visibleTextRun(run: ParagraphLayoutRun, environment: LineLayoutEnvironment) {
  if (run.type !== 'text' && run.type !== 'field') return undefined;
  const r: ParagraphTextBearingRun = run;
  // These are authored units, rather than formatting-only seams: a ruby base,
  // note marker, fitText unit, noBreakHyphen owner, upright tate-chu-yoko cell
  // or explicitly advanced space.
  if (r.optionalHyphen || r.ruby || r.rubyBaseContinuation || r.noteRef || r.fitTextVal != null || r.noBreakRanges?.length
    || r.noBreakBefore || r.noBreakAfter || r.eastAsianVert || r.spaceAdvancePt !== undefined
    || r.listLabel !== undefined) return undefined;
  const text = run.type === 'text' ? run.text : resolveFieldText(run as FieldRun, environment);
  const { type: _type, ...properties } = run;
  const projected = { ...properties, type: 'text' as const, text,
    isLink: 'isLink' in run ? run.isLink : false,
    hyperlink: 'hyperlink' in run ? run.hyperlink : null };
  return projected as Extract<ParagraphTextBearingRun, { type: 'text' }>;
}

type SequenceRun = Extract<ParagraphTextBearingRun, { type: 'text' }> & Readonly<{
  typographyInput?: RunTypographyAcquisitionInput;
}>;

function formattingKey(run: SequenceRun, environment: LineLayoutEnvironment): string {
  const input = run.typographyInput;
  const effective = <T>(value: TypographyValueInput<T> | undefined, fallback: T | undefined) =>
    value?.status === 'valid' && value.value !== null ? value.value : fallback;
  // Closed projection of resolved layout/paint facts. Never serialize a source
  // run wholesale: parser sidecars also carry sourceText, field instructions,
  // revision ids and lexical spellings that must not partition glyph streams.
  // Paint is not part of it (paintKey, FORMATTING_SEAM_NO_BREAK); any other
  // difference delimits sequences: changed-format shaping is not established
  // by the identical-format invariant.
  const record = {
    fontSize: run.fontSize, fontFamily: run.fontFamily,
    fontFamilyHighAnsi: run.fontFamilyHighAnsi, fontFamilyEastAsia: run.fontFamilyEastAsia,
    fontFamilyCs: run.fontFamilyCs, fontSlots: run.fontSlots, fontHint: run.fontHint,
    fontSizeCs: run.fontSizeCs, bold: run.bold, italic: run.italic,
    boldCs: run.boldCs, italicCs: run.italicCs, rtl: run.rtl, cs: run.cs,
    // No §17.3.2.20 language: a language seam is not a sequence boundary
    // (SequenceLanguages).
    vertAlign: effective(input?.verticalAlign, run.vertAlign ?? undefined),
    position: effective(input?.positionPt, run.position),
    charSpacing: input?.characterSpacingPt ?? run.charSpacing,
    charScale: input?.characterScale ?? run.charScale,
    kerning: input?.kerningThresholdPt ?? run.kerning,
    snapToGrid: input?.snapToGrid ?? run.snapToGrid,
    allCaps: run.allCaps, smallCaps: run.smallCaps,
    effects: run.effects,
    // (Colour, shading, highlight, underline and strike are paint: paintKey.)
    emphasisMark: run.emphasisMark,
    // ECMA-376 §17.3.2.4 groups borders only when every attribute agrees.
    // Public borders omit theme/shadow/frame facts retained by the parser.
    border: run.border ? {
      ...run.border, val: input?.border?.val.value ?? run.border.style,
      themeColor: input?.border?.themeColor.value || undefined,
      themeTint: input?.border?.themeTint.value || undefined,
      themeShade: input?.border?.themeShade.value || undefined,
      shadow: effective(input?.border?.shadow, undefined),
      frame: effective(input?.border?.frame, undefined),
    } : undefined,
    hyperlink: run.hyperlink, hyperlinkAnchor: run.hyperlinkAnchor,
    // Markup colors/decorations depend on kind and effective author color, not
    // revision identity. Final view does not paint revision markup.
    revision: environment.showTrackedChanges === true && run.revision ? {
      kind: run.revision.kind,
      color: environment.revisionAuthorColor?.(run.revision.author) ?? '#C00000',
    } : undefined,
    textBoxLineFloor: (run as SequenceRun & { textBoxLineFloor?: boolean }).textBoxLineFloor,
    textBoxVertical: (run as SequenceRun & { textBoxVertical?: boolean }).textBoxVertical,
  };
  return JSON.stringify(record, (_key, value: unknown) =>
    value && typeof value === 'object' && !Array.isArray(value)
      ? Object.fromEntries(Object.entries(value).filter(([, v]) => v != null)
        .sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0))
      : value);
}

/** Identity of the paint of `run`: the only run properties that a formatting
 * seam may differ in without ending a text sequence
 * (FORMATTING_SEAM_NO_BREAK). An allow-list, so a property that is not named
 * here always ends one: colour, shading, highlight, underline, strike, and
 * the one paint input retained paint reads from the run itself (an auto-fill
 * composite picks automatic text colour differently from an equal explicit
 * fill, `wordAutoTextColor`). They change no advance, metric or break, and
 * no line-breaking code reads them from a segment: the segments of the
 * sequence carry its first run's, and the retained line gives every run's
 * text its own paint over the one shaped text (layout/paragraph.ts
 * paintSpanPlan). An emphasis mark is not paint here: native source units
 * read it. (A paragraph rule that reads the underline or strike of the
 * paragraph's runs, as kinsoku-off-edges.ts japaneseOffOrdinarySource does,
 * reads the runs and is no seam.) */
export function paintKey(run: Pick<ParagraphTextBearingRun, 'color' | 'colorAuto' | 'background' | 'highlight'
  | 'underline' | 'underlineStyle' | 'underlineColor' | 'strikethrough' | 'doubleStrikethrough'>
  & Readonly<{ typographyInput?: RunTypographyAcquisitionInput }>): string {
  // (No value holds the separator: colours, booleans and style tokens.)
  return `${run.color ?? null}\n${run.colorAuto ?? false}\n${run.background ?? null}\n${run.highlight ?? null}\n${
    run.underline}\n${run.underlineStyle ?? null}\n${run.underlineColor ?? null}\n${run.strikethrough}\n${
    run.doubleStrikethrough ?? false}\n${run.typographyInput?.autoFillShading === true}`;
}

/** No cursively joining letter lies below U+0600. */
const MAY_JOIN = /[^\u0000-\u05ff]/u;

/** Whether text of a paint seam's sequence is cursive: Canvas fills a shaped
 * text whole, and paint tells the runs of one text apart by where their
 * clusters stand (TextPlacement.paintSpans). In a cursive script (Unicode
 * Joining_Type: Arabic, Syriac, N'Ko, Mongolian, Adlam and the others) the
 * glyphs do not stand where their clusters do: a letter's form and extent
 * depend on its neighbours, and Canvas applies no tracking between joined
 * letters, so a condensed word is drawn narrower than its clusters. Neither
 * a clip nor a part drawn apart gives each letter there its paint. A
 * sequence that holds such text therefore holds one paint: each paint is a
 * text of its own, shaped and painted as before paint seams were joined. */
function cursive(text: string): boolean {
  return MAY_JOIN.test(text) && hasCursiveJoining(text);
}

/** Two code units that are clusters of their own whatever stands around
 * them: the class of core graphemeClusterOffsets' fast path (none is
 * Extend, ZWJ, SpacingMark, Prepend, Hangul jamo or Regional_Indicator, and
 * an Extended_Pictographic joins only after ZWJ) without CR and LF. */
const APART =
  /^[\u0000-\u0009\u000b\u000c\u000e-\u02ff\u0370-\u0482\u048a-\u052f\u2000-\u200b\u200e-\u206f\u20a0-\u20cf\u2100-\u214f\u2200-\u22ff\u3000-\u3029\u3030-\u303f\u3041-\u3096\u309b-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uff01-\uff9d]{2}$/;

/** The part of the next run that goes on the grapheme cluster (UAX #29)
 * `before` ends in, or '' at a seam between clusters. `before` is the end
 * of the text so far, `after` the next run's text. */
function clusterRest(before: string, after: string): string {
  if (before === '' || after === '' || APART.test(before.slice(-1) + after[0])) return '';
  // (Enough of each side to hold the cluster at the seam.)
  const tail = before.slice(-16);
  const head = after.slice(0, 16);
  const end = graphemeClusterOffsets(tail + head).find((boundary) => boundary >= tail.length) ?? tail.length + head.length;
  return head.slice(0, end - tail.length);
}

/** Whether a paint seam inside a grapheme cluster cannot be painted as the
 * rest of the cluster drawn apart (TextPaintOp.paintSpan): that rest is
 * more than marks without an advance (General_Category Mn, Me; a spacing
 * part, as a ZWJ continuation, a second regional indicator or a spacing
 * vowel, has no place of its own inside the cluster's advance), or the
 * text is right-to-left (`rtl`: the run, or any text of its sequence; the
 * parts of a piece then stand in visual order). */
function clusterStaysWhole(rest: string, rtl: boolean): boolean {
  return rest !== '' && (rtl || !/^[\p{Mn}\p{Me}]+$/u.test(rest));
}

/** Whether the paints of the seam between `before` and `after` cannot be
 * drawn apart in one shaped text (`cursive`, `clusterStaysWhole`). */
export function inkJoinsAcross(before: string, after: string): boolean {
  return cursive(before) || cursive(after)
    || clusterStaysWhole(clusterRest(before, after), hasStrongRtl(before) || hasStrongRtl(after));
}

/** The languages of one stretch of a sequence's displayed text: the
 * §17.3.2.20 axes (w:val, w:eastAsia, w:bidi) and the script-class language
 * (ParagraphTextFacts.langScriptClass) of the run that owns it, as that run
 * carries them. */
export interface SequenceLanguageRange {
  /** UTF-16 end offset in the sequence's displayed text. */
  readonly end: number;
  readonly lang: string | undefined;
  readonly langEastAsia: string | undefined;
  readonly langBidi: string | undefined;
  readonly langScriptClass: string | undefined;
  /** ParagraphTextFacts.langEastAsiaAutomatic / langBidiAutomatic of that run. */
  readonly langEastAsiaAutomatic: boolean | undefined;
  readonly langBidiAutomatic: boolean | undefined;
}

/**
 * The languages of a sequence whose runs do not all name the same ones.
 *
 * Runs that differ only in language are one sequence: a language is not
 * formatting that ends a word, a kerning pair's context or a grapheme
 * cluster. The sequence's displayed text is instead covered by contiguous
 * ranges (ascending `end`; the last ends with the text), each carrying the
 * whole language tuple of one run. Every range boundary is a grapheme cluster
 * boundary (UAX #29) of the whole displayed text: a cluster that spans runs
 * (a base and its combining mark, variation selector or ZWJ continuation, an
 * Indic conjunct) belongs to the run of its first unit, so it is shaped whole
 * in one language. A range boundary is never a segment boundary: a piece of
 * text crossing ranges is one segment whose shape request carries them, and
 * the text service shapes its stretches apart only where the faces or the
 * applied Canvas language differ (segment-builder.ts pushSegmentPiece). The
 * break opportunities are those of the same text without the seam; the
 * lines are too wherever the shaped advances agree (language-parts.ts states
 * the invariant).
 *
 * Absent when every run names the same languages (always, in a document
 * without languages): the sequence run's own fields then hold for all of it.
 */
export interface SequenceLanguages {
  readonly languageRanges?: readonly SequenceLanguageRange[];
}

/** Identity of the languages `run` names, '' when it names none. The w:val
 * axis enters as its effective tag (canvasLanguageTag: x-none, ill-formed and
 * absent tags are one state), and not at all on a run forced onto the
 * complex-script slot (§17.3.2.7 w:cs, §17.3.2.30 w:rtl), which never uses
 * it. w:eastAsia and w:bidi stay as written: regional font selection and the
 * bidi digit rule read them raw. */
function languageKey(run: SequenceRun): string {
  // A run naming no language (every run of a document without languages)
  // takes no tag work at all.
  if (run.lang === undefined && run.langEastAsia === undefined && run.langBidi === undefined
    && run.langScriptClass === undefined) return '';
  // A run forced onto the complex-script slot (§17.3.2.7 w:cs, §17.3.2.30
  // w:rtl) never uses the w:val language or the East Asian Canvas axis.
  const forced = run.cs === true || run.rtl === true;
  const western = forced ? undefined : canvasLanguageTag(run.lang);
  if (western === undefined && run.langEastAsia === undefined && run.langBidi === undefined
    && run.langScriptClass === undefined) return '';
  // An automatic axis (§17.3.2.20, named empty) changes shaping only
  // through the Canvas language its slot would select (scriptSlotLanguage):
  // it withholds a tag that would otherwise name a language, and a script-class
  // language outranks both axes. The flag enters the key only then.
  const axesApply = run.langScriptClass === undefined;
  // The East Asian slot stays reachable on a forced run only through
  // w:hint="eastAsia" (§17.3.2.26), so the flag matters there too.
  const eastAsiaAutomatic = axesApply && (!forced || run.fontHint === 'eastAsia')
    && run.langEastAsiaAutomatic === true
    && canvasLanguageTag(run.langEastAsia) !== undefined;
  const bidiAutomatic = axesApply && run.langBidiAutomatic === true
    && canvasLanguageTag(run.langBidi) !== undefined;
  // w:eastAsia and w:bidi stay as written: regional font selection,
  // punctuation layout and the bidi digit rule read them raw.
  return JSON.stringify([western ?? null, run.langEastAsia ?? null, run.langBidi ?? null,
    // The class language by its effective tag (canvasLanguageTag), so
    // equivalent spellings (ar-SA, AR-sa) are one state; an explicit empty
    // class names none and stays '' (it outranks the other axes).
    run.langScriptClass === undefined ? null : canvasLanguageTag(run.langScriptClass) ?? '',
    ...(eastAsiaAutomatic || bidiAutomatic ? [eastAsiaAutomatic, bidiAutomatic] : [])]);
}

/** Whether a grapheme cluster boundary at `offset` of `text` can be
 * suppressed in some context, judged from the two scalars around it alone.
 * Below U+0300 the only Grapheme_Cluster_Break values are Control, CR, LF
 * and Other, so only CR LF joins (UAX #29 GB3): Latin seams cost nothing.
 * Otherwise `a`, the scalar before and the scalar after are segmented: every
 * rule that suppresses the boundary using context before the preceding
 * scalar (GB9c, GB11, GB12/GB13) needs that scalar to be Extend or ZWJ, which
 * joins it to the `a`, or a Regional_Indicator pair, which is one cluster;
 * every other rule is decided by the pair. Three clusters thus prove a
 * boundary in any context. A possible join is then decided by segmenting the
 * whole text ({@link languageRanges}), never by this test. */
function seamMayJoin(text: string, offset: number): boolean {
  const before = text.charCodeAt(offset - 1);
  const after = text.charCodeAt(offset);
  if (before < 0x300 && after < 0x300) return before === 0x0d && after === 0x0a;
  const trail = before >= 0xdc00 && before <= 0xdfff && offset > 1 ? 2 : 1;
  const lead = after >= 0xd800 && after <= 0xdbff && offset + 1 < text.length ? 2 : 1;
  return graphemeClusterOffsets(`a${text.slice(offset - trail, offset + lead)}`).length < 2;
}

/** Whether any font slot of `run` names a symbol-encoded font. */
function namesSymbolFont(run: SequenceRun): boolean {
  const slots = [run.fontSlots?.direct, run.fontSlots?.theme].flatMap((fonts) => fonts
    ? [fonts.ascii, fonts.highAnsi, fonts.eastAsia, fonts.complexScript] : []);
  return [run.fontFamily, run.fontFamilyHighAnsi, run.fontFamilyEastAsia, run.fontFamilyCs, ...slots]
    .some((family) => isSymbolFontFamily(family));
}

/** One run's stretch of a sequence: where its displayed text starts, with
 * its {@link languageKey}. Recorded only where the key changes. */
interface LanguageStretch {
  start: number;
  readonly key: string;
  readonly run: SequenceRun;
}

/**
 * The {@link SequenceLanguages} ranges of a sequence's displayed `text`,
 * given its runs' stretches in order.
 *
 * A stretch boundary inside a grapheme cluster moves forward to the end of
 * that cluster, so the cluster stays with the run of its first unit; a
 * stretch that lies wholly inside such a cluster covers nothing. The clusters
 * are those of the whole text, found by segmenting it once (and only when a
 * boundary may fall inside one, {@link seamMayJoin}): every boundary is then
 * judged in its full UAX #29 context, however long the cluster or the text.
 * The work is linear in the text.
 */
function languageRanges(
  text: string,
  stretches: LanguageStretch[],
  firstKey: string,
): readonly SequenceLanguageRange[] | undefined {
  if (stretches.some((stretch) => stretch.start > 0 && stretch.start < text.length
    && seamMayJoin(text, stretch.start))) {
    const clusters = graphemeClusterOffsets(text);
    let cluster = 0;
    for (const stretch of stretches) {
      while (cluster < clusters.length && clusters[cluster]! < stretch.start) cluster += 1;
      // The first cluster start at or after the stretch (else the text end).
      if (stretch.start > 0) stretch.start = clusters[cluster] ?? text.length;
    }
  }
  const ranges: { end: number; key: string; run: SequenceRun }[] = [];
  for (const [index, stretch] of stretches.entries()) {
    const end = stretches[index + 1]?.start ?? text.length;
    if (end <= stretch.start) continue;
    const previous = ranges.at(-1);
    if (previous?.key === stretch.key) previous.end = end;
    else ranges.push({ end, key: stretch.key, run: stretch.run });
  }
  // One range in the first run's languages is the sequence run itself.
  if (ranges.length === 0 || (ranges.length === 1 && ranges[0]!.key === firstKey)) return undefined;
  return Object.freeze(ranges.map(({ end, run }) => Object.freeze({
    end, lang: run.lang, langEastAsia: run.langEastAsia, langBidi: run.langBidi,
    langScriptClass: run.langScriptClass,
    langEastAsiaAutomatic: run.langEastAsiaAutomatic, langBidiAutomatic: run.langBidiAutomatic,
  })));
}

/**
 * Library invariant: formatting-only source seams never enter the glyph/token
 * stream. ECMA-376 §§17.3.2.25/.19 separate the content container from its
 * resolved run formatting/kerning threshold; this normalization does not infer
 * another Office kerning switch or fitting allowance. Every layout consumer
 * uses the same concatenated sequence, so a separator pair exists exactly when
 * that separator is in the measured range, including emergency prefixes.
 *
 * Source ownership remains a separate UTF-16 map for comments, revisions and
 * field results. Tabs and real font/property changes remain semantic boundaries
 * in the ordinary segment builder. One key per source run, one join per sequence
 * and one source sweep keep normalization linear in input size.
 *
 * §17.3.2.20 languages are not such boundaries: runs differing only in
 * language are one sequence that records which stretch is in which languages
 * ({@link SequenceLanguages}). A sequence whose runs agree records nothing,
 * so text without languages is acquired exactly as if none existed.
 *
 * Paint is not one either (FORMATTING_SEAM_NO_BREAK): runs differing only in
 * {@link paintKey} are one sequence, unless the later run begins with
 * U+0020 (WORD_SOURCE_RUN_SPACE_SEQUENCE keeps that seam).
 */
export function acquireTextSequences(
  runs: readonly ParagraphLayoutRun[],
  environment: LineLayoutEnvironment,
  displayText: (text: string, run: Extract<ParagraphTextBearingRun, { type: 'text' }>) => string,
): ReadonlyMap<number, TextSequence> {
  const sequences = new Map<number, TextSequence>();
  let start = -1;
  let key: string | undefined;
  let first: SequenceRun | undefined;
  let firstLanguages = '';
  // The runs' language stretches, recorded from the first run whose
  // languages differ from the sequence's first: a sequence of one language
  // state (every sequence of a document without languages) records nothing.
  let stretches: LanguageStretch[] | undefined;
  // FORMATTING_SEAM_NO_BREAK: the paint of the run before.
  let paint = '';
  // The end of the text of the sequence so far (asked at a paint seam).
  const tail = (): string => {
    let text = '';
    for (let index = texts.length - 1; index >= 0 && text.length < 16; index -= 1) text = texts[index]! + text;
    return text;
  };
  // Whether the sequence so far holds a paint seam, and one inside a cluster.
  let seams = false;
  let cut = false;
  // Whether the sequence so far holds cursive (0) or right-to-left (1)
  // text, asked at a paint seam: `checked` of its `texts` hold none.
  const checked = [0, 0];
  const sequenceHolds = (kind: 0 | 1, test: (text: string) => boolean): boolean => {
    while (checked[kind]! < texts.length) {
      if (test(texts[checked[kind]!]!)) return true;
      checked[kind]! += 1;
    }
    return false;
  };
  let texts: string[] = [];
  // The displayed text of a sequence with a language seam, for its ranges:
  // collected from the first seam on (the runs before it are displayed
  // again then), so a sequence of one language state buffers nothing.
  let displays: string[] | undefined;
  let sources: TextSequenceSource[] = [];
  let optionalHyphens: TextSequence['optionalHyphens'][number][] = [];
  let offset = 0;
  const finish = () => {
    if (first && sources.length > 1) {
      const text = texts.join('');
      const run: SequenceRun & { languageRanges?: readonly SequenceLanguageRange[] } = { ...first, text,
        ...(first.typographyInput ? { typographyInput: Object.freeze({
          ...first.typographyInput, sourceText: text,
        }) } : {}),
      };
      // (Only a sequence with a language seam: the run of one without is as
      // before languages.)
      if (stretches && displays) {
        const ranges = languageRanges(displays.join(''), stretches, firstLanguages);
        if (ranges) run.languageRanges = ranges;
      }
      sequences.set(start, {
        run: Object.freeze(run),
        sources: Object.freeze(sources),
        optionalHyphens: Object.freeze(optionalHyphens),
      });
    }
    start = -1;
    first = undefined;
    stretches = undefined;
    texts = [];
    checked[0] = checked[1] = 0;
    seams = cut = false;
    displays = undefined;
    sources = [];
    optionalHyphens = [];
    offset = 0;
  };
  for (const [runIndex, run] of runs.entries()) {
    // ECMA-376 §17.13.5: deleted/moved-away content has no final-view glyphs or breaks.
    // It contributes neither formatting nor a shaping seam to visible neighbors;
    // markup view retains its own revision formatting and source ownership.
    const revisionKind = (run as { revision?: { kind?: string } }).revision?.kind;
    if (revisionIsOmitted(revisionKind, environment.showTrackedChanges)) continue;
    if (first && run.type === 'text' && 'optionalHyphen' in run && run.optionalHyphen) {
      // The unselected marker has no glyph and no shaping seam, even when
      // its conditional glyph uses a different font or paint style. Preserve
      // its source/format owner separately from the uninterrupted sequence.
      optionalHyphens.push(Object.freeze({ offset, runIndex, run }));
      sources.push(Object.freeze({ runIndex, start: offset, end: offset }));
      continue;
    }
    const visible = visibleTextRun(run, environment);
    const scopeKey = visible ? environment.layoutServices?.text.sourceScopeKey?.({
      text: displayText(visible.text, visible), fontSizePt: visible.fontSize,
      fonts: visible.fontSlots?.direct ?? { ascii: visible.fontFamily,
        highAnsi: visible.fontFamilyHighAnsi ?? visible.fontFamily,
        eastAsia: visible.fontFamilyEastAsia ?? visible.fontFamily,
        complexScript: visible.fontFamilyCs ?? visible.fontFamily },
      themeFonts: visible.fontSlots?.theme, themeFontPresence: visible.fontSlots?.themePresent,
      weight: (visible.rtl || visible.cs ? visible.boldCs : visible.bold) ? 700 : 400,
      style: (visible.rtl || visible.cs ? visible.italicCs : visible.italic) ? 'italic' : 'normal',
      complexScript: visible.rtl === true || visible.cs === true,
      fontHint: visible.fontHint, eastAsiaLanguage: visible.langEastAsia,
    }) : undefined;
    // (Field reads first: a run naming no language takes no call.)
    const languages = visible && (visible.lang !== undefined || visible.langEastAsia !== undefined
      || visible.langBidi !== undefined || visible.langScriptClass !== undefined) ? languageKey(visible) : '';
    // Symbol-encoded text (§17.3.3.30) is font codes, not text of a
    // language, and its conversion reads only the run's own raw w:eastAsia
    // (the §17.3.2.26 slot of each code): such runs keep that one input as a
    // sequence boundary, as before languages. Every other language axis stays
    // in the sequence's language ranges. (A run naming no East Asian language
    // builds the key as before languages.)
    const nextKey = visible ? JSON.stringify(visible.langEastAsia !== undefined && namesSymbolFont(visible) ? [
      formattingKey(visible, environment), scopeKey === 'mixed' ? runIndex : scopeKey ?? null,
      visible.langEastAsia,
    ] : [
      formattingKey(visible, environment), scopeKey === 'mixed' ? runIndex : scopeKey ?? null,
    ]) : undefined;
    const display = visible ? displayText(visible.text, visible) : '';
    const nextPaint = visible ? paintKey(visible) : '';
    // FORMATTING_SEAM_NO_BREAK: a seam where only the paint changes does not
    // end the sequence, unless the run begins with U+0020 (that seam is
    // WORD_SOURCE_RUN_SPACE_SEQUENCE's) or the two paints cannot be drawn
    // apart in one shaped text (cursive text, clusterStaysWhole): there each
    // run is shaped and painted as its own text, as before paint seams were
    // joined.
    const rest = visible && first && nextPaint !== paint ? clusterRest(tail(), display) : '';
    if (!visible || nextKey !== key || (nextPaint !== paint ? display.charCodeAt(0) === 0x20
      || cursive(display) || sequenceHolds(0, cursive)
      || (rest !== ''
        && clusterStaysWhole(rest, visible.rtl === true || hasStrongRtl(display) || sequenceHolds(1, hasStrongRtl)))
      // (Text of the paint before it, after such a seam of the sequence.)
      : (seams && cursive(display)) || (cut && hasStrongRtl(display)))) finish();
    else if (first && nextPaint !== paint) {
      seams = true;
      cut ||= rest !== '';
    }
    key = nextKey;
    if (!visible) continue;
    paint = nextPaint;
    if (!first) {
      start = runIndex;
      first = visible;
      firstLanguages = languages;
    } else if (stretches) {
      if (languages !== stretches.at(-1)!.key) stretches.push({ start: offset, key: languages, run: visible });
    } else if (languages !== firstLanguages) {
      stretches = [{ start: 0, key: firstLanguages, run: first }, { start: offset, key: languages, run: visible }];
      // The sequence so far, displayed again: every source with displayed
      // text is a visible run (an optional hyphen has none).
      displays = sources.filter((source) => source.end > source.start).map((source) => {
        const prior = visibleTextRun(runs[source.runIndex]!, environment)!;
        return displayText(prior.text, prior);
      });
    }
    texts.push(visible.text);
    displays?.push(display);
    sources.push(Object.freeze({ runIndex, start: offset, end: offset + display.length }));
    offset += display.length;
  }
  finish();
  return sequences;
}
