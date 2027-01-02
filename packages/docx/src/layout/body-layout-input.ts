import type { SectionLayoutContext } from '../layout-context.js';
import type {
  DocParagraph,
  DocxTextRun,
  HeadersFooters,
  PageBorders,
  SectionProps,
} from '../types.js';
import {
  resolveAcquiredSectionLayoutContext,
  type BodySectionIndexInput,
  type BodySectionOccurrence,
  type SectionPageLayoutPolicy,
} from './context.js';
import type { SectionStartType, AuthoredBreak } from './paginator.js';
import type { DocxCompatProfile } from './compat-profile.js';
import { snapshotPlainData } from './plain-data.js';
import {
  projectPageBackgroundLayoutInput,
  sectionOwnerPhysicalPageExtent,
  type PageBackgroundAcquisitionInput,
  type PageBackgroundLayoutInput,
} from './page-background.js';
import type { DeepReadonly, LayoutDiagnostic, SourceRef } from './types.js';
import type { LayoutParagraphBlock } from './layout-source-store.js';
import {
  wordSectionMarkRole,
  wordSectionStartReplacesPageBreak,
  wordHiddenParagraphPageBreakEntries,
} from './body-pagination-compatibility.js';

/** ECMA-376 §17.11.1/.23 define the mark kind independently of the separator
 * story's ordinary/continuation role. Default is an absent producer fact, not
 * an explicitly authored mark. A producer must validate control
 * semantics/formatting before emitting a mode. */
export type NoteSeparatorMark = 'short' | 'full' | 'none';
export type NoteSeparatorInput = NoteSeparatorMark | 'default';

/** Effective character properties of one character. No run means an
 * effectively hidden character, which differs from an absent character.
 * Parser-private run keys (for example typography acquisition) are retained
 * verbatim. */
export interface ReservedNoteSeparatorCharacterInput {
  readonly run?: DeepReadonly<DocxTextRun>;
  /** A tracked insertion; revision metadata is not retained. */
  readonly insertion?: boolean;
}

/** One reserved separator story (ECMA-376 §17.18.33 `separator`,
 * `continuationSeparator` or `continuationNotice`) in its closed shape: no
 * paragraph is an empty story, a paragraph without a rule is a
 * paragraph-only story, and a rule always comes with its paragraph. */
export interface ReservedNoteSeparatorStoryInput {
  readonly rule?: Readonly<{
    /** Present only when the producer established the control's rule meaning. */
    mark?: Exclude<NoteSeparatorMark, 'none'>;
    control: ReservedNoteSeparatorCharacterInput;
  }>;
  readonly paragraph?: Readonly<{
    paragraph: DeepReadonly<DocParagraph>;
    /** Absent when the story authors no paragraph mark. */
    contentMark?: ReservedNoteSeparatorCharacterInput;
    /** Presence only; numbering/frame properties are not retained. */
    numbered?: boolean;
    framed?: boolean;
  }>;
}

export interface ReservedNoteSeparatorStoriesInput {
  readonly separator: ReservedNoteSeparatorStoryInput;
  readonly continuationSeparator: ReservedNoteSeparatorStoryInput;
  readonly continuationNotice: ReservedNoteSeparatorStoryInput;
}

/** Parser-boundary facts retained once per document for the reserved
 * separator stories a producer admitted; the WordprocessingML parser does not
 * emit them. The source-model adapter replaces them with
 * {@link ReservedNoteSeparatorRolesInput} before the layout source is sealed,
 * so layout never reads the raw wire. */
export interface ReservedNoteSeparatorsInput {
  readonly footnote?: ReservedNoteSeparatorStoriesInput;
  readonly endnote?: ReservedNoteSeparatorStoriesInput;
}

export type ReservedNoteSeparatorRole = keyof ReservedNoteSeparatorStoriesInput;

/** Canonical definition of one reserved separator story: a source definition
 * shared by every page occurrence, never a numbered note. */
export interface ReservedNoteSeparatorDefinitionInput {
  readonly role: ReservedNoteSeparatorRole;
  /** Closed reserved story root (`footnote`/`endnote` + `reserved:*`). */
  readonly root: SourceRef;
  /** The story's authored paragraph `[0]`. `hidden` follows the shared
   * §17.3.1.29/§17.3.2.41 policy for an inkless paragraph whose mark vanishes:
   * it stays source-addressable but owns neither flow nor ink. */
  readonly paragraph?: Readonly<{ source: SourceRef; hidden: boolean }>;
  /** The U+0003/U+0004 control at `[0, 0]`; its mark selects Short/Full. */
  readonly rule?: Readonly<{
    mark: Exclude<NoteSeparatorMark, 'none'>;
    control: SourceRef;
    /** Effective explicit control colour (`#RRGGBB`), absent for auto. */
    color?: string;
  }>;
}

export type ReservedNoteSeparatorDefinitionsInput = Readonly<
  Record<ReservedNoteSeparatorRole, ReservedNoteSeparatorDefinitionInput>
>;

/** At most six canonical definitions per document (two note kinds, three roles). */
export interface ReservedNoteSeparatorRolesInput {
  readonly footnote?: ReservedNoteSeparatorDefinitionsInput;
  readonly endnote?: ReservedNoteSeparatorDefinitionsInput;
}

/** Ordinary DOCX separator story roles that can retain an effective
 * paragraph. DOCX continuation notices keep no story geometry. */
export type SelectedNoteSeparatorRole = 'separator' | 'continuationSeparator';

/** Canonical definition of the ordinary DOCX footnote continuation notice
 * (§17.18.33 `continuationNotice`): a `selected:continuation-notice` root
 * shared by every page occurrence and its `paragraphCount` paragraphs. It is
 * consumed where a producer's reserved notice is (one reserve per page whose
 * note continues), so it has that definition's shape. */
export interface SelectedNoteContinuationNoticeInput extends ReservedNoteSeparatorDefinitionInput {
  readonly role: 'continuationNotice';
  readonly paragraph: Readonly<{ source: SourceRef; hidden: false }>;
  readonly paragraphCount: number;
}

/** Raw parser-boundary effective paragraphs of selected
 * separator stories. The source-model adapter replaces them
 * with {@link SelectedNoteSeparatorDefinitionsInput} before sealing. */
export type SelectedNoteSeparatorParagraphsInput = Readonly<
  Partial<Record<SelectedNoteSeparatorRole, readonly DeepReadonly<DocParagraph>[]>>
>;

/** Canonical definition of one ordinary DOCX selected story: a `selected:*`
 * root (never native `reserved:*` provenance or a DOCX note id) shared by
 * every page occurrence, its `paragraphCount` paragraphs `[0..n)`, and the
 * paragraph holding its marker (or `[0]` without one). Its mark stays the
 * role's existing Short/Full/None separator mode. */
export interface SelectedNoteSeparatorDefinitionInput {
  readonly role: SelectedNoteSeparatorRole;
  readonly root: SourceRef;
  readonly paragraph: SourceRef;
  readonly paragraphCount: number;
}

export type SelectedNoteSeparatorDefinitionsInput = Readonly<
  Partial<Record<SelectedNoteSeparatorRole, SelectedNoteSeparatorDefinitionInput>>
>;

export interface BodyParagraphSourceInput {
  readonly kind: 'paragraph';
  readonly source: SourceRef;
  readonly pageBreakBefore: boolean;
  readonly keepLines: boolean;
  readonly keepNext: boolean;
  readonly widowControl: boolean;
  /** WORD_TEXT_FRAME_PRECEDING_TEXT_PUSH: detached from paragraph-gap flow. */
  readonly textFrameMember?: true;
  /** §17.3.1.11 framePr presence; 'drop-cap' when dropCap is drop or margin. */
  readonly framed?: 'frame' | 'drop-cap';
  readonly spaceBeforePt: number;
  readonly spaceAfterPt: number;
  readonly contextualSpacing: boolean;
  readonly styleId: string | null;
  /** Source-level visibility used only for pagination look-ahead across unmeasured blocks. */
  readonly inkless?: boolean;
  /** Parser-established text/line-break-only content, including an empty mark; excludes objects. */
  readonly onlyTextualContent?: boolean;
  /** At least one inline picture and nothing else but text. */
  readonly onlyTextAndPictures?: true;
  /** WORD_PAGE_BREAK_LINE_OCCUPANCY: the paragraph follows a break paragraph
   * and its raw source holds only measured text runs (no break, no section
   * properties), with
   * no field open around it (parser break_line_source). */
  readonly measuredText?: true;
  /** WORD_PAGE_BREAK_LINE_OCCUPANCY: the paragraph carries note shapes
   * after its own content (parser-model withNoteShapeHostParagraph). */
  readonly carriedAnchorRuns?: true;
  /** WORD_PAGE_BREAK_LINE_OCCUPANCY: the paragraph is only its mark, with no
   * content (carried note shapes included), no anchors (bookmarks, comment
   * ranges) and no numbering,
   * borders or shading. */
  readonly markOnly?: true;
  /** Bookmarks (§17.13.6.2) of an inkless paragraph. A mark that is not laid
   * out (sectionMarkRole 'collapse-mark') leaves them to the next section. */
  readonly bookmarks?: readonly string[];
  /** WORD_HIDDEN_ANCHOR_PARAGRAPH_JOINS_NEXT and WORD_SECTION_MARK_DRAWINGS_JOIN_NEXT:
   * the paragraph is laid out without extent; its authored space after, which
   * folds as that of an empty section mark, and whether a section mark goes on
   * to the next page with the paragraph it joins. */
  readonly joinsNext?: Readonly<{ spaceAfterPt: number; movesWithNext: boolean }>;
  /** The section mark takes no place
   * (WORD_CONTINUOUS_SECTION_MARK_SPACING, WORD_SECTION_MARK_PAGE_BREAK). */
  readonly sectionMarkRole?: 'collapse-mark';
  readonly pageOwnedAnchorOccurrenceIds?: readonly string[];
}

/** §17.4.57 least distances between a floating table and the text around it. */
export type TableTextDistances = Readonly<{ leftPt: number; rightPt: number; topPt: number; bottomPt: number }>;

export interface BodyTableSourceInput {
  readonly kind: 'table';
  readonly source: SourceRef;
  readonly rowCount?: number;
  /** §17.4.57 page/margin-positioned table whose exclusion can affect earlier text. */
  readonly pageOwnedFloatingTable?: boolean;
  /** One whose horizontal place is that of the page or its margins, whatever
   * its vertical place: its distances from text. */
  readonly pagePlacedFloatingTable?: TableTextDistances;
  /** §17.4.57 table positioned from its anchor paragraph. */
  readonly textAnchoredFloatingTable?: boolean;
}

export interface BodyAdjacentTableGroupInput {
  readonly kind: 'adjacent-table-group';
  readonly logicalSequenceId: string;
  readonly source: SourceRef;
  readonly tables: readonly BodyTableSourceInput[];
}

export type BodyStoryReferenceSet = Readonly<{
  default: SourceRef | null;
  first: SourceRef | null;
  even: SourceRef | null;
}>;

export interface BodySectionLayoutInput {
  readonly sectionOccurrenceId: string;
  readonly source: SourceRef;
  readonly startType: SectionStartType;
  readonly context: DeepReadonly<SectionLayoutContext>;
  readonly pageNumbering: Readonly<{ start: number | null; format: string | null }>;
  readonly titlePage: boolean;
  readonly evenAndOddHeaders: boolean;
  readonly headers: BodyStoryReferenceSet;
  readonly footers: BodyStoryReferenceSet;
  readonly pageBordersAuthored: boolean;
  readonly pageBorders: DeepReadonly<PageBorders> | null;
  readonly pageLayout: DeepReadonly<SectionPageLayoutPolicy>;
  /** Bookmarks of the collapsed mark that ends the section before: they
   * resolve to the place where this section starts. */
  readonly openingBookmarks?: readonly string[];
}

export type BodyLayoutSequenceEntryFor<TSection> =
  | Readonly<{ kind: 'body-block'; block: BodyParagraphSourceInput | BodyTableSourceInput }>
  | BodyAdjacentTableGroupInput
  | Readonly<{
      kind: 'authored-break';
      source: SourceRef;
      break: AuthoredBreak;
      origin?: 'authored' | 'coverPageSynthetic';
      parity?: 'odd' | 'even';
      sameSourceParagraphAsPrevious?: boolean;
      /** Measurement input for the inkless line preceding a leading column break. */
      leadingLine?: LayoutParagraphBlock;
      /** word-page-break-line-occupancy: measurement input for the line a
       * page break shares with its own paragraph mark. */
      breakLine?: LayoutParagraphBlock;
      /** The break paragraph has pageBreakBefore, applied with the line. */
      breakLineStartsPage?: true;
      /** The authored families the break line is measured with (parser-model
       * breakLineFamilies). */
      breakLineFamilies?: readonly string[];
      /** The next entry is the §14.8.3.38 split mark that the line replaces
       * where layout places it (compatibility mode 15). */
      breakLineSplitMark?: true;
      /** The splitter discarded preserved spaces before this break. */
      breakLineSpaces?: true;
      /** WORD_SECTION_MARK_PAGE_BREAK: the following section start opens the
       * page this break asks for. */
      sectionStartReplacesBreak?: true;
    }>
  | Readonly<{
      kind: 'begin-section';
      source: SourceRef;
      section: TSection;
      /** word-page-break-line-occupancy: the break line of a paragraph
       * holding only a page break whose mark ends the previous section, where
       * this page-advancing start stands for the break. */
      breakLine?: LayoutParagraphBlock;
      breakLineStartsPage?: true;
      /** The authored families the break line is measured with (parser-model
       * breakLineFamilies). */
      breakLineFamilies?: readonly string[];
      /** The section before ends in a paragraph mark that would stand alone
       * on the page a page break or its pageBreakBefore opens. */
      endingMarkAlone?: true;
    }>
  | Readonly<{
      kind: 'consume-source';
      source: SourceRef;
      reason: 'hidden-paragraph';
      /** Parse facts of the hidden paragraph (§17.3.1.23, §17.3.1.11). */
      pageBreakBefore?: true;
      framed?: 'frame' | 'drop-cap';
    }>;

export type BodyLayoutSequenceEntry = BodyLayoutSequenceEntryFor<BodySectionLayoutInput>;


const PAGE_OBJECT_INSTANCE = 'page-object:';

/** The story source of the producer page object at `ordinal` in the
 * document's list: a header-class page story (laid out and painted like one)
 * under its own instance, so no story-kind dispatch needs to know it. Each
 * object is its own story, so objects never acquire each other's geometry. */
export function pageObjectStorySource(ordinal: number): SourceRef {
  return Object.freeze({
    story: 'header' as const,
    storyInstance: `${PAGE_OBJECT_INSTANCE}${ordinal}`,
    path: [],
  });
}

/** Whether a source lies in a producer page-object story. */
export function isPageObjectSource(source: SourceRef): boolean {
  return source.story === 'header' && source.storyInstance.startsWith(PAGE_OBJECT_INSTANCE);
}

/** A producer page object (never DOCX): the story of the drawings anchored to
 * one physical page, and those of its drawings that wrap that page's body,
 * registered at the page's start like page-owned anchors. */
export interface PageObjectInput {
  /** The physical page, 0-based. */
  readonly pageIndex: number;
  readonly source: SourceRef;
  readonly wrapAnchors: readonly Readonly<{ occurrenceId: string; paragraphSource: SourceRef }>[];
}

export interface BodyLayoutInput {
  /** Document compatibility profile; absent means DEFAULT_DOCX_COMPAT_PROFILE. */
  readonly compat?: DocxCompatProfile;
  readonly source: SourceRef;
  readonly initialSection: BodySectionLayoutInput;
  readonly sequence: readonly BodyLayoutSequenceEntry[];
  /** Producer page objects, by page; absent for DOCX. */
  readonly pageObjects?: readonly PageObjectInput[];
  /** Immutable parse facts; attached only after geometry convergence. */
  readonly parserDiagnostics?: readonly LayoutDiagnostic[];
  /** ECMA-376 §17.2.1 background of every page, bound to one retained image
   * resource per physical page size the sections produce. */
  readonly pageBackground?: PageBackgroundLayoutInput;
  /** §17.11 document-end note stories, in authored numbering order. */
  readonly endnoteIds?: readonly string[];
  /** Footnote ids the body references more than once, each with the
   * `sequence` index of its last reference (progressive publication). */
  readonly repeatedFootnoteLastEntries?: readonly Readonly<{ id: string; entryIndex: number }>[];
  readonly noteLayoutSettings?: Readonly<{
    footnotePosition: string;
    /** §17.11.21 footnote position of each body section, in section order
     * (WORD_FOOTNOTE_BENEATH_TEXT). */
    sectionFootnotePositions?: readonly string[];
    endnotePosition: string;
    footnoteNumbering?: NoteNumberingInput;
    endnoteNumbering?: NoteNumberingInput;
    sectionNoteNumbering?: readonly SectionNoteNumberingInput[];
    footnoteSeparator?: NoteSeparatorInput;
    endnoteSeparator?: NoteSeparatorInput;
    endnoteContinuationSeparator?: NoteSeparatorInput;
    footnoteContinuationSeparator?: NoteSeparatorInput;
    footnoteContinuationUsesSeparator?: true;
    /** Parser-boundary only; rejected by the sealed layout source. */
    footnoteSeparatorParagraphs?: SelectedNoteSeparatorParagraphsInput;
    endnoteSeparatorParagraphs?: SelectedNoteSeparatorParagraphsInput;
    /** Canonical ordinary DOCX formatted story definitions; each replaces
     * only the scalar band height of its role, never its mark. */
    footnoteSeparatorStories?: SelectedNoteSeparatorDefinitionsInput;
    endnoteSeparatorStories?: SelectedNoteSeparatorDefinitionsInput;
    /** Parser-boundary only; rejected by the sealed layout source. */
    footnoteContinuationNoticeParagraphs?: readonly DeepReadonly<DocParagraph>[];
    /** Canonical ordinary DOCX footnote continuation notice. */
    footnoteContinuationNotice?: SelectedNoteContinuationNoticeInput;
    /** Parser-boundary only; rejected by the sealed layout source. */
    reservedSeparators?: ReservedNoteSeparatorsInput;
    /** Canonical reserved separator definitions; they replace the scalar
     * separator modes for their note kind. */
    reservedSeparatorRoles?: ReservedNoteSeparatorRolesInput;
  }>;
}

/** ECMA-376 §17.11.17/.18 numFmt, §17.11.20 numStart and §17.11.19
 * numRestart for one note kind. */
export interface NoteNumberingInput {
  /** ST_NumberFormat (§17.18.59), or `custom:<pattern>` for a custom
   * numFmt/@format; WORD_NOTE_NUMBER_FORMAT_DEFAULTS when not authored. */
  readonly format: string;
  /** First automatic note number; 1 when not authored. */
  readonly start: number;
  /** ST_RestartNumber (§17.18.74); continuous when not authored. */
  readonly restart?: 'continuous' | 'eachSect' | 'eachPage';
}

/** Effective note numbering of one section (§17.11.5/.11 over the
 * document-wide §17.11.4/.12 facts), in body section order. */
export interface SectionNoteNumberingInput {
  readonly footnote: NoteNumberingInput;
  readonly endnote: NoteNumberingInput;
}

export interface BodyLayoutAcquisitionInput {
  readonly pageObjects?: readonly PageObjectInput[];
  readonly compat: DocxCompatProfile;
  readonly sectionIndex: BodySectionIndexInput;
  readonly evenAndOddHeaders: boolean;
  readonly parserDiagnostics?: readonly LayoutDiagnostic[];
  readonly endnoteIds?: readonly string[];
  readonly repeatedFootnoteLastEntries?: readonly Readonly<{ id: string; entryIndex: number }>[];
  readonly noteLayoutSettings: Readonly<{
    footnotePosition: string;
    sectionFootnotePositions?: readonly string[];
    endnotePosition: string;
    footnoteNumbering?: NoteNumberingInput;
    endnoteNumbering?: NoteNumberingInput;
    sectionNoteNumbering?: readonly SectionNoteNumberingInput[];
    footnoteSeparator?: NoteSeparatorInput;
    endnoteSeparator?: NoteSeparatorInput;
    endnoteContinuationSeparator?: NoteSeparatorInput;
    footnoteContinuationSeparator?: NoteSeparatorInput;
    footnoteSeparatorParagraphs?: SelectedNoteSeparatorParagraphsInput;
    endnoteSeparatorParagraphs?: SelectedNoteSeparatorParagraphsInput;
    footnoteContinuationNoticeParagraphs?: readonly DeepReadonly<DocParagraph>[];
    reservedSeparators?: ReservedNoteSeparatorsInput;
  }>;
  readonly pageLayoutSettings: Readonly<{
    physicalSectionParity?: boolean;
    mirrorMargins: boolean;
    gutterAtTop: boolean;
    bookFoldPrinting: boolean;
    bookFoldRevPrinting: boolean;
    printTwoOnOne: boolean;
  }>;
  /** §17.2.1 document background (parser-gated by §17.15.1.26). */
  readonly pageBackground?: PageBackgroundAcquisitionInput | null;
  readonly sequence: readonly BodyLayoutSequenceEntryFor<Readonly<{
    sectionOccurrenceId: string;
    startType: string;
  }>>[];
}

export function normalizeSectionStartType(value: string | null | undefined): SectionStartType {
  switch (value) {
    case 'continuous':
    case 'nextColumn':
    case 'nextPage':
    case 'oddPage':
    case 'evenPage':
      return value;
    default:
      return 'nextPage';
  }
}

export function bodyStoryReferences(
  stories: HeadersFooters,
  story: 'header' | 'footer',
  markerBodyIndex: number | null,
): BodyStoryReferenceSet {
  const prefix = markerBodyIndex === null ? null : `section:${markerBodyIndex}`;
  const reference = (kind: 'default' | 'first' | 'even'): SourceRef | null => (
    stories[kind] === null
      ? null
      : {
          story,
          storyInstance: prefix === null ? kind : `${prefix}:${kind}`,
          path: [],
        }
  );
  return Object.freeze({
    default: reference('default'),
    first: reference('first'),
    even: reference('even'),
  });
}

function sectionProps(occurrence: BodySectionOccurrence): SectionProps {
  return {
    ...occurrence.geometry,
    titlePage: occurrence.titlePage,
    evenAndOddHeaders: false,
    sectionStart: occurrence.startType,
    columns: occurrence.columns,
    textDirection: occurrence.textDirection,
    docGridType: occurrence.docGridType,
    docGridLinePitch: occurrence.docGridLinePitch,
    docGridCharSpace: occurrence.docGridCharSpace,
    pageNumType: occurrence.pageNumType,
    vAlign: occurrence.vAlign,
    lineNumbering: occurrence.lineNumbering,
  };
}

function sectionInput(
  occurrence: BodySectionOccurrence,
  acquired: BodyLayoutAcquisitionInput,
): BodySectionLayoutInput {
  const markerBodyIndex = occurrence.markerBodyIndex;
  return Object.freeze({
    sectionOccurrenceId: occurrence.sectionOccurrenceId,
    source: markerBodyIndex === null
      ? Object.freeze({ story: 'body' as const, storyInstance: 'body', path: Object.freeze([]) })
      : Object.freeze({
          story: 'body' as const,
          storyInstance: 'body',
          path: Object.freeze([markerBodyIndex]),
        }),
    startType: normalizeSectionStartType(occurrence.startType),
    context: Object.freeze(resolveAcquiredSectionLayoutContext(
      sectionProps(occurrence),
      occurrence.sectionBidi,
      occurrence.sectionFlow,
    )),
    pageNumbering: Object.freeze({
      start: occurrence.pageNumType?.start ?? null,
      format: occurrence.pageNumType?.fmt ?? null,
    }),
    titlePage: occurrence.titlePage,
    evenAndOddHeaders: acquired.evenAndOddHeaders,
    headers: bodyStoryReferences(occurrence.headers, 'header', markerBodyIndex),
    footers: bodyStoryReferences(occurrence.footers, 'footer', markerBodyIndex),
    pageBordersAuthored: occurrence.pageBordersAuthored,
    pageBorders: occurrence.pageBorders,
    pageLayout: Object.freeze({
      physicalGeometry: Object.freeze({ ...occurrence.geometry }),
      columns: occurrence.columns,
      textDirection: occurrence.textDirection ?? 'lrTb',
      gutterPt: occurrence.gutterPt,
      rtlGutter: occurrence.rtlGutter,
      sheetOrientation: occurrence.sheetOrientation,
      ...acquired.pageLayoutSettings,
    }),
  });
}

/** WORD_SECTION_MARK_DRAWINGS_JOIN_NEXT: a section mark that moves with the
 * next paragraph is laid out in that paragraph's section, after its start, so
 * that it is kept with it as any joining paragraph. */
function moveJoiningSectionMarks(sequence: BodyLayoutSequenceEntry[]): void {
  for (let index = sequence.length - 2; index >= 0; index -= 1) {
    const mark = sequence[index]!;
    if (mark.kind !== 'body-block' || mark.block.kind !== 'paragraph' || !mark.block.joinsNext?.movesWithNext) continue;
    const next = sequence[index + 1]!;
    if (next.kind === 'begin-section') [sequence[index], sequence[index + 1]] = [next, mark];
  }
}

export function projectBodyLayoutInput(acquired: BodyLayoutAcquisitionInput): BodyLayoutInput {
  const sections = new Map(acquired.sectionIndex.occurrences.map((occurrence) => [
    occurrence.sectionOccurrenceId,
    sectionInput(occurrence, acquired),
  ]));
  const initialOccurrence = acquired.sectionIndex.occurrences[0];
  if (!initialOccurrence) throw new Error('DOCX body requires a final section owner');
  const initialSection = sections.get(initialOccurrence.sectionOccurrenceId)!;
  const pageBackground = projectPageBackgroundLayoutInput(
    acquired.pageBackground,
    [...sections.values()].map((section) => sectionOwnerPhysicalPageExtent(
      section.context,
      section.pageLayout,
    )),
  );
  const markCollapses = acquired.compat.loneSectionMarkCollapses;
  const markRole = (index: number) => acquired.compat.sectionEndKeepsEmptyParagraph
    ? undefined : wordSectionMarkRole(
      acquired.sequence, index, markCollapses, acquired.compat.sectionMarkBelowTableKeepsLine);
  const hiddenPageBreaks = wordHiddenParagraphPageBreakEntries(acquired.sequence);
  // The spacing role depends only on the authored section start type, already
  // present in the acquisition sequence. Resolve section owners and roles in
  // one pass so no second body-sized sequence is retained transiently.
  const sequence: BodyLayoutSequenceEntry[] = acquired.sequence.map((entry, index) => {
    if (entry.kind === 'begin-section') {
      const section = sections.get(entry.section.sectionOccurrenceId);
      if (!section) throw new Error(`Missing body section owner: ${entry.section.sectionOccurrenceId}`);
      const mark = acquired.sequence[index - 1];
      if (mark?.kind === 'body-block' && mark.block.kind === 'paragraph' && mark.block.bookmarks
        && markRole(index - 1) === 'collapse-mark') {
        return Object.freeze({
          ...entry, section: Object.freeze({ ...section, openingBookmarks: mark.block.bookmarks }),
        });
      }
      return Object.freeze({ ...entry, section });
    }
    if (entry.kind === 'consume-source') {
      return hiddenPageBreaks.has(index)
        ? Object.freeze({ kind: 'authored-break' as const, source: entry.source, break: 'pageBreakBefore' as const })
        : entry;
    }
    if (entry.kind === 'authored-break') {
      return markCollapses && wordSectionStartReplacesPageBreak(acquired.sequence, index)
        ? Object.freeze({ ...entry, sectionStartReplacesBreak: true as const })
        : entry;
    }
    // Every role belongs to an inkless mark.
    if (entry.kind !== 'body-block' || entry.block.kind !== 'paragraph' || !entry.block.inkless) return entry;
    const sectionMarkRole = markRole(index);
    if (sectionMarkRole === undefined) return entry;
    return Object.freeze({
      ...entry,
      block: Object.freeze({
        ...entry.block,
        sectionMarkRole,
      }),
    });
  });
  moveJoiningSectionMarks(sequence);
  // Immutability boundary for this engine-acquired body input, not a trust
  // boundary: snapshotPlainData returns a frozen copy and reuses roots and
  // block layouts it has already processed. In production its explicit checks
  // reject functions, symbols, non-finite numbers and non-array objects whose
  // prototype is not Object.prototype or null with a TypeError; it reads
  // enumerable getters (a getter that throws also surfaces as a TypeError)
  // and preserves cycles. Rejecting accessors, cycles and proxies needs the
  // strict pre-pass, which validation-policy.ts disables in production.
  return snapshotPlainData({
    source: { story: 'body', storyInstance: 'body', path: [] },
    compat: acquired.compat,
    initialSection,
    sequence,
    parserDiagnostics: acquired.parserDiagnostics ?? [],
    endnoteIds: acquired.endnoteIds ?? [],
    repeatedFootnoteLastEntries: acquired.repeatedFootnoteLastEntries ?? [],
    noteLayoutSettings: acquired.noteLayoutSettings,
    ...(acquired.pageObjects && acquired.pageObjects.length > 0
      ? { pageObjects: acquired.pageObjects } : {}),
    ...(pageBackground === null ? {} : { pageBackground }),
  }, 'DOCX body layout input') as BodyLayoutInput;
}
