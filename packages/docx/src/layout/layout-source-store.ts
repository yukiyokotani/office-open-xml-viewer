import { japaneseOffOrdinarySource } from './kinsoku-off-edges.js';
import type { StyleReference } from './reference-fields.js';
import type {
  BodyElement,
  DocNote,
  EmbeddedFontRef,
  SectionProps,
  TblpPr,
} from '../types.js';
import type { BodyAcquisitionInputProjections } from './acquisition-input-projections.js';
import type { BodyLayoutInput } from './body-layout-input.js';
import type { DocumentLayoutSettings } from '../layout-context.js';
import type { ImageMetadataRecord, MathOccurrence } from './resources.js';
import { mathDrawingKeys } from './math-drawings.js';
import type { PaintResourceDescriptor, PaintResourceRegistry, SourceRef } from './types.js';
import type { ParagraphAcquisitionInput, ParagraphLayoutSource } from './text.js';
import type { DeepReadonly, ParsedUnsupportedTextBoxBlock } from './types.js';
import { imageResourceKey, sourceKey, vmlPictureResourceKey, vmlStrokeResourceKey, vmlEdgeResourceKey } from './source-key.js';
import { indexSealedPaintResourceDescriptors } from './paint-resources.js';
import { sealPlainData } from './plain-data.js';
import {
  isReservedNoteSeparatorInstance,
  reservedNoteSeparatorRole,
} from './reserved-note-separators.js';
import {
  isAcquiredNoteSeparatorStoryRuns,
  isNoteSeparatorMarkerRun,
  isSelectedNoteSeparatorInstance,
  selectedContinuationNoticeSource,
  selectedNoteSeparatorSource,
} from './selected-note-separators.js';
import {
  projectTableColumnLayoutInput,
  projectEffectiveTablePreferredWidthPt,
  type TableLayoutSource,
  type TableSourceAcquisitionInput,
} from './table-source-acquisition.js';

export interface LayoutSourceAcquisition {
  readonly acquisitionInputs: BodyAcquisitionInputProjections;
  effectiveTablePositioning(table: TableLayoutSource): DeepReadonly<TblpPr> | null;
  publicAnchorBridge(
    source: SourceRef,
    runIndex: number,
  ): Readonly<{ occurrenceId: string; pageOwned: boolean }> | null;
}

export interface LayoutParagraphAcquisitionFact {
  readonly source: SourceRef;
  readonly publicAnchorBridges: readonly (Readonly<{ occurrenceId: string; pageOwned: boolean }> | null)[];
  readonly numberingMarkerFallbackFontSizePt: number | null;
}

export type LayoutParagraphBlock = ParagraphAcquisitionInput & Readonly<{ type: 'paragraph' }>;
export type LayoutTableBlock = TableLayoutSource & Readonly<{ type: 'table' }>;
export type LayoutFlowBlock = LayoutParagraphBlock | LayoutTableBlock;
export type LayoutCellBlock =
  | LayoutFlowBlock
  | DeepReadonly<Exclude<BodyElement, { type: 'paragraph' | 'table' }>>;
export type LayoutStoryBlock =
  | LayoutCellBlock
  | ParsedUnsupportedTextBoxBlock;
export type LayoutStoryNote = DeepReadonly<Omit<DocNote, 'content'>> & Readonly<{
  content: readonly LayoutCellBlock[];
}>;

export interface LayoutTableAcquisitionFact {
  readonly source: SourceRef;
  readonly input: TableSourceAcquisitionInput;
}

export interface LayoutSourceAcquisitionFacts {
  readonly paragraphs: readonly LayoutParagraphAcquisitionFact[];
  readonly tables: readonly LayoutTableAcquisitionFact[];
}

export interface LayoutSourceFontFacts {
  readonly familyClasses: Readonly<Record<string, string>>;
  readonly familyPitches: Readonly<Record<string, string>>;
  /** §17.8.3.13 PANOSE-1 per font-table name; absent in hand-built sources. */
  readonly familyPanoses?: Readonly<Record<string, string>>;
  /** §17.8.3.20 `w:sig@csb0` per font-table name; absent in hand-built sources. */
  readonly familyCodePages?: Readonly<Record<string, string>>;
  /** §17.8.3.1 `w:altName` names per primary font-table name, in authored
   * order; absent when the document declares none. */
  readonly familyAltNames?: Readonly<Record<string, readonly string[]>>;
  readonly majorFamily: string | null;
  readonly minorFamily: string | null;
  readonly embeddedFonts: readonly EmbeddedFontRef[];
  readonly renderedFamilies: readonly string[];
  readonly scriptCjkLanguage?: import('@silurus/ooxml-core').CjkLang | null;
  readonly defaultBodyFontSizePt: number;
  /** Producer line boxes (DocumentSettings.__plainFontLineBoxes). */
  readonly plainLineBoxes?: boolean;
  /** Producer line boxes (DocumentSettings.__libreOfficeLineBoxes). */
  readonly libreOfficeLineBoxes?: boolean;
  /** DocumentSettings.__libreOfficeMsWordGridMetrics. */
  readonly libreOfficeMsWordGridMetrics?: boolean;
  /** Lines leave out the line gap (DocxCompatProfile.leavesOutLineGap, or
   * DocumentSettings.__libreOfficeNoExternalLeading). */
  readonly noExternalLeading?: boolean;
}

export interface LayoutBlockRepository {
  readonly body: readonly LayoutStoryBlock[];
  readonly footnotes: readonly LayoutStoryNote[];
  readonly endnotes: readonly LayoutStoryNote[];
  /** Registered reserved separator roots; never numbered notes. */
  readonly reservedNoteRoots: readonly SourceRef[];
  readonly sources: readonly SourceRef[];
  /** The block at `source`, which has to be there. */
  resolve(source: SourceRef): LayoutFlowBlock;
  /** The block at `source`, if it is one: a marker between blocks is not. */
  find(source: SourceRef): LayoutFlowBlock | undefined;
  storyRoot(source: SourceRef): readonly LayoutStoryBlock[];
}

export interface FatalParseFact {
  readonly message: string;
  readonly pageSize: Readonly<{ widthPt: number; heightPt: number }>;
}

export interface LayoutSourceDocumentFacts {
  readonly hasCustomKinsokuRules?: true;
  readonly kinsoku: Readonly<{
    enabled: boolean;
    lineStartForbidden: readonly number[];
    lineEndForbidden: readonly number[];
    spacedLineStartForbidden?: readonly number[];
    spacedLineEndForbidden?: readonly number[];
  }>;
  /** DocumentLayoutSettings.establishedKinsoku, its sets spelled out. */
  readonly establishedKinsoku?: Readonly<{
    kinsoku: Readonly<{ enabled: boolean; lineStartForbidden: readonly number[]; lineEndForbidden: readonly number[] }>;
    hasCustomKinsokuRules?: true;
  }>;
  readonly defaultTabPt: number;
  readonly characterSpacingControl?: string;
  readonly mathDefJc?: string;
  readonly documentHasEastAsianText: boolean;
  readonly normalStyleFontSizePt: number;
  readonly compat: DocumentLayoutSettings['compat'];
}

/** Complete parser-independent input accepted by both model and stream adapters. */
export interface LayoutSourceStoreInput {
  readonly bodyLayoutInput: BodyLayoutInput;
  readonly blockRepository: LayoutBlockRepositoryInput;
  readonly acquisitionFacts: LayoutSourceAcquisitionFacts;
  readonly section: Readonly<SectionProps>;
  readonly documentLayoutFacts: LayoutSourceDocumentFacts;
  readonly fonts: LayoutSourceFontFacts;
  readonly fontFamilyCharsets: Readonly<Record<string, string>>;
  readonly mathOccurrences: readonly MathOccurrence[];
  readonly imageMetadata: readonly ImageMetadataRecord[];
  readonly paintDescriptors: readonly PaintResourceDescriptor[];
  readonly hasPaginationFields: boolean;
  readonly requiresDomVerticalGlyphLayout: boolean;
  /** Whether any text names a §17.3.2.20 run language (run-language-
   * capability.ts). False: no run language is ever judged, so the text
   * service keeps the measurer identity and work of untagged text. */
  readonly carriesRunLanguage?: boolean;
  /** Paragraphs with a reference field (reference-fields.ts); absent when the
   * document has none. */
  readonly referenceParagraphs?: readonly SourceRef[];
  /** With referenceParagraphs: the bookmarks of the body in source order, by
   * the paragraph that holds them or follows them. */
  readonly bookmarkParagraphs?: readonly Readonly<{ source: SourceRef; names: readonly string[] }>[];
  /** The styles that a STYLEREF field of a header or footer can name. */
  readonly styleReferences?: readonly StyleReference[];
  readonly fatalParse: FatalParseFact | null;
}

/**
 * One sealed document source for acquisition, layout, and paint. It deliberately
 * contains no public `DocxDocumentModel`; compatibility models live outside this
 * graph. Every collection and projection supplied here belongs to one acquisition
 * snapshot, so later public-model mutation cannot alter layout or paint facts.
 */
export interface LayoutSourceStore extends Readonly<Omit<LayoutSourceStoreInput, 'blockRepository' | 'acquisitionFacts' | 'paintDescriptors' | 'documentLayoutFacts'>> {
  /** Conservative library capability, not an OOXML wrap rule. Computed once
   * from every sealed story so a later/page-owned anchor cannot change native
   * segment topology when an earlier paragraph resumes on another page. */
  readonly nativeUnitBodyBandHasFloatingSource: boolean;
  readonly blocks: LayoutBlockRepository;
  readonly acquisition: LayoutSourceAcquisition;
  readonly paintResources: PaintResourceRegistry;
  readonly documentLayoutSettings: DocumentLayoutSettings;
}

const layoutSourceStores = new WeakSet<object>();

export function isLayoutSourceStore(value: unknown): value is LayoutSourceStore {
  return value !== null && typeof value === 'object' && layoutSourceStores.has(value);
}

type LayoutSourceStoreBaseInput = Omit<LayoutSourceStoreInput, 'bodyLayoutInput'>;

function assertExactOwnKeys(
  value: object,
  expected: readonly string[],
  label: string,
): void {
  const actual = Object.keys(value).sort();
  const canonical = [...expected].sort();
  if (actual.length !== canonical.length
    || actual.some((key, index) => key !== canonical[index])) {
    throw new TypeError(`${label} has unexpected fields: ${actual.join(',')}`);
  }
}

function assertExactMembership(
  actual: ReadonlySet<string>,
  expected: ReadonlySet<string>,
  label: string,
): void {
  const missing = [...expected].filter((key) => !actual.has(key));
  const extra = [...actual].filter((key) => !expected.has(key));
  if (missing.length !== 0 || extra.length !== 0) {
    throw new TypeError(`${label} membership mismatch; missing=${missing.join(',')} extra=${extra.join(',')}`);
  }
}

/** Canonical reserved and ordinary DOCX separator definitions must together
 * name exactly the registered reserved roots, and their paragraph/control refs
 * must resolve to the participants acquired for them. Raw parser wire is never
 * sealed. */
function validateReservedNoteSeparatorRoles(
  input: BodyLayoutInput,
  blocks: LayoutBlockRepository,
): void {
  const settings = input.noteLayoutSettings;
  if (settings?.reservedSeparators !== undefined || settings?.footnoteSeparatorParagraphs !== undefined
    || settings?.endnoteSeparatorParagraphs !== undefined
    || settings?.footnoteContinuationNoticeParagraphs !== undefined) {
    throw new TypeError('Note separator wire must be normalized before sealing');
  }
  const defined = new Set<string>();
  for (const kind of ['footnote', 'endnote'] as const) {
    const stories = kind === 'footnote' ? settings?.footnoteSeparatorStories : settings?.endnoteSeparatorStories;
    if (stories && settings?.reservedSeparatorRoles?.[kind]) {
      throw new TypeError(`Native and DOCX ${kind} separator stories cannot both be sealed`);
    }
    for (const [role, definition] of Object.entries(stories ?? {})) {
      if (role !== 'separator' && role !== 'continuationSeparator') {
        throw new TypeError(`Invalid note separator story definition: ${role}`);
      }
      const mode = kind === 'endnote'
        ? role === 'separator' ? settings?.endnoteSeparator : settings?.endnoteContinuationSeparator
        : role === 'separator' ? settings?.footnoteSeparator : settings?.footnoteContinuationSeparator;
      const root = selectedNoteSeparatorSource(role, [], kind);
      const count = definition?.paragraphCount;
      const markerIndex = definition?.paragraph.path[0];
      if (!definition || definition.role !== role || sourceKey(definition.root) !== sourceKey(root)
        || !Number.isSafeInteger(count) || count! < 1 || definition.paragraph.path.length !== 1
        || !Number.isSafeInteger(markerIndex) || markerIndex! < 0 || markerIndex! >= count!
        || sourceKey(definition.paragraph) !== sourceKey({ ...root, path: [markerIndex!] })
        || (mode !== 'short' && mode !== 'full' && mode !== 'none')) {
        throw new TypeError(`Invalid note separator story definition: ${kind}:${role}`);
      }
      defined.add(sourceKey(root));
      const story = blocks.storyRoot(root);
      const paragraph = blocks.resolve(definition.paragraph);
      if (story.length !== count || story[markerIndex!] !== paragraph
        || story.some((block) => block.type !== 'paragraph' || !isAcquiredNoteSeparatorStoryRuns(block.runs))
        || story.some((block) => block !== paragraph && block.type === 'paragraph' && block.runs.some(isNoteSeparatorMarkerRun))) {
        throw new TypeError(`Note separator story paragraph mismatch: ${sourceKey(root)}`);
      }
    }
  }
  const notice = settings?.footnoteContinuationNotice;
  if (notice) {
    if (settings?.reservedSeparatorRoles?.footnote) {
      throw new TypeError('Native and DOCX footnote continuation notices cannot both be sealed');
    }
    const root = selectedContinuationNoticeSource();
    const count = notice.paragraphCount;
    if (notice.role !== 'continuationNotice' || sourceKey(notice.root) !== sourceKey(root)
      || !Number.isSafeInteger(count) || count < 1 || notice.paragraph.hidden !== false || notice.rule !== undefined
      || sourceKey(notice.paragraph.source) !== sourceKey(selectedContinuationNoticeSource([0]))) {
      throw new TypeError('Invalid footnote continuation notice definition');
    }
    defined.add(sourceKey(root));
    const story = blocks.storyRoot(root);
    if (story.length !== count || story.some((block) => block.type !== 'paragraph')) {
      throw new TypeError(`Footnote continuation notice paragraph mismatch: ${sourceKey(root)}`);
    }
  }
  for (const kind of ['footnote', 'endnote'] as const) {
    const definitions = settings?.reservedSeparatorRoles?.[kind];
    if (!definitions) continue;
    assertExactOwnKeys(definitions, ['separator', 'continuationSeparator', 'continuationNotice'],
      'Reserved note separator definitions');
    for (const [role, definition] of Object.entries(definitions)) {
      const { root } = definition;
      if (definition.role !== role || root.story !== kind || root.path.length !== 0
        || reservedNoteSeparatorRole(root) !== role) {
        throw new TypeError(`Invalid reserved note separator definition: ${kind}:${role}`);
      }
      defined.add(sourceKey(root));
      const story = blocks.storyRoot(root);
      const paragraph = definition.paragraph
        ? blocks.resolve(definition.paragraph.source) : undefined;
      if (definition.paragraph ? story.length !== 1 || story[0] !== paragraph || paragraph?.type !== 'paragraph'
        || sourceKey(definition.paragraph.source) !== sourceKey({ ...root, path: [0] })
        : story.length !== 0) {
        throw new TypeError(`Reserved note separator paragraph mismatch: ${sourceKey(root)}`);
      }
      if (definition.rule) {
        const control = paragraph?.type === 'paragraph' ? paragraph.runs[0] : undefined;
        if (sourceKey(definition.rule.control) !== sourceKey({ ...root, path: [0, 0] })
          || control?.type !== 'text' || control.noteSeparatorCharacter !== 'rule-control') {
          throw new TypeError(`Reserved note separator control mismatch: ${sourceKey(root)}`);
        }
      }
    }
  }
  assertExactMembership(
    new Set(blocks.reservedNoteRoots.map(sourceKey)),
    defined,
    'Reserved note separator root',
  );
}

function validateBodyLayoutSources(
  input: BodyLayoutInput,
  blocks: LayoutBlockRepository,
): void {
  validateReservedNoteSeparatorRoles(input, blocks);
  const requireStory = (source: SourceRef | null): void => {
    if (!source) return;
    blocks.storyRoot(source);
  };
  const requireBodyOccurrence = (source: SourceRef): void => {
    if (source.story !== 'body' || source.storyInstance !== 'body'
      || source.path.length !== 1 || blocks.body[source.path[0]!] === undefined) {
      throw new TypeError(`Unknown body layout occurrence source: ${sourceKey(source)}`);
    }
  };
  const validateSection = (section: BodyLayoutInput['initialSection']): void => {
    for (const source of [
      section.headers.default, section.headers.first, section.headers.even,
      section.footers.default, section.footers.first, section.footers.even,
    ]) requireStory(source);
  };
  if (input.source.story !== 'body' || input.source.storyInstance !== 'body'
    || input.source.path.length !== 0) {
    throw new TypeError('Body layout input requires the canonical body root');
  }
  validateSection(input.initialSection);
  for (const entry of input.sequence) {
    requireBodyOccurrence(entry.kind === 'body-block' ? entry.block.source : entry.source);
    if (entry.kind === 'body-block') {
      const block = blocks.resolve(entry.block.source);
      if (block.type !== entry.block.kind) throw new TypeError('Body layout block source kind mismatch');
    } else if (entry.kind === 'adjacent-table-group') {
      for (const table of entry.tables) {
        if (blocks.resolve(table.source).type !== 'table') {
          throw new TypeError('Adjacent table source kind mismatch');
        }
      }
    } else if (entry.kind === 'begin-section') {
      validateSection(entry.section);
    }
  }
}

function validateResourceManifests(
  blocks: LayoutBlockRepository,
  facts: LayoutSourceAcquisitionFacts,
  mathOccurrences: readonly MathOccurrence[],
  imageMetadata: readonly ImageMetadataRecord[],
  paintDescriptors: readonly PaintResourceDescriptor[],
  bodyLayoutInput: BodyLayoutInput,
): void {
  const imageKeys = new Set<string>();
  const imageKindByKey = new Map<string, 'image' | 'picture-bullet'>();
  const chartKeys = new Set<string>();
  const mathKeys = new Set<string>();
  const mathSourceByKey = new Map<string, string>();
  const addImage = (key: string, kind: 'image' | 'picture-bullet' = 'image'): void => {
    if (imageKeys.has(key)) throw new TypeError(`Duplicate canonical image resource: ${key}`);
    imageKeys.add(key);
    imageKindByKey.set(key, kind);
  };
  for (const fact of facts.paragraphs) {
    const paragraph = blocks.resolve(fact.source);
    if (paragraph.type !== 'paragraph') continue;
    if (fact.publicAnchorBridges.length !== paragraph.runs.length) {
      throw new TypeError(`Paragraph anchor bridge cardinality mismatch: ${sourceKey(fact.source)}`);
    }
    if (paragraph.numbering?.picBulletImagePath) {
      addImage(imageResourceKey(fact.source, paragraph.numbering.picBulletImagePath), 'picture-bullet');
    }
    paragraph.runs.forEach((run, runIndex) => {
      const runSource: SourceRef = { ...fact.source, path: [...fact.source.path, runIndex] };
      if (run.type === 'image') addImage(imageResourceKey(runSource, run.imagePath));
      if (run.type === 'chart') {
        if (chartKeys.has(run.resourceKey)) throw new TypeError(`Duplicate canonical chart resource: ${run.resourceKey}`);
        chartKeys.add(run.resourceKey);
      }
      if (run.type === 'math') {
        if (mathKeys.has(run.resourceKey)) throw new TypeError(`Duplicate canonical math resource: ${run.resourceKey}`);
        mathKeys.add(run.resourceKey);
        mathSourceByKey.set(run.resourceKey, sourceKey(run.source));
      }
      if (run.type === 'shape' && run.textBoxInput?.kind === 'compatibility') {
        for (const textBoxParagraph of run.textBoxInput.paragraphs) {
          if (textBoxParagraph.image) {
            addImage(imageResourceKey({
              ...textBoxParagraph.source,
              path: [...textBoxParagraph.source.path, 0],
            }, textBoxParagraph.image.imagePath));
          }
        }
      }
      if (run.type === 'shape') for (const edge of run.vmlEdgeStrokes ?? []) {
        if (edge.image) addImage(vmlEdgeResourceKey(runSource, edge.edge));
      }
      if (run.type === 'shape' && run.vmlStrokeFill) {
        addImage(vmlStrokeResourceKey(runSource, run.vmlStrokeFill.imagePath));
      }
      if (run.type === 'shape' && run.vmlPicture) {
        addImage(vmlPictureResourceKey(runSource, run.vmlPicture.imagePath));
      }
      if (run.type === 'shape' && run.fill?.fillType === 'image') {
        addImage(imageResourceKey(runSource, run.fill.imagePath));
      }
    });
  }
  for (const fill of bodyLayoutInput.pageBackground?.fills ?? []) {
    if (fill.kind === 'image') for (const resource of fill.resources) addImage(resource.resourceKey);
  }
  const metadataKeys = new Set(imageMetadata.map((record) => record.resourceKey));
  if (metadataKeys.size !== imageMetadata.length) throw new TypeError('Duplicate image metadata resource');
  assertExactMembership(metadataKeys, imageKeys, 'Image metadata');

  const occurrenceKeys = new Set<string>();
  for (const occurrence of mathOccurrences) {
    if (occurrenceKeys.has(occurrence.resourceKey)) throw new TypeError('Duplicate math occurrence resource');
    occurrenceKeys.add(occurrence.resourceKey);
    if (mathSourceByKey.get(occurrence.resourceKey) !== sourceKey(occurrence.source)) {
      throw new TypeError(`Math occurrence source mismatch: ${occurrence.resourceKey}`);
    }
  }
  assertExactMembership(occurrenceKeys, mathKeys, 'Math occurrence');

  const drawingKeys = new Set(mathOccurrences.flatMap(mathDrawingKeys));
  const paintKeys = new Set<string>();
  const paintImageKeys = new Set<string>();
  const paintChartKeys = new Set<string>();
  const paintMathKeys = new Set<string>();
  for (const descriptor of paintDescriptors) {
    if (paintKeys.has(descriptor.resourceKey)) throw new TypeError('Duplicate paint resource descriptor');
    paintKeys.add(descriptor.resourceKey);
    if (descriptor.kind === 'image' || descriptor.kind === 'picture-bullet') {
      paintImageKeys.add(descriptor.resourceKey);
      if (imageKindByKey.get(descriptor.resourceKey) !== descriptor.kind) {
        throw new TypeError(`Image paint resource kind mismatch: ${descriptor.resourceKey}`);
      }
    } else if (descriptor.kind === 'chart') {
      paintChartKeys.add(descriptor.resourceKey);
    } else {
      paintMathKeys.add(descriptor.resourceKey);
    }
  }
  assertExactMembership(paintKeys, new Set([...imageKeys, ...chartKeys, ...drawingKeys]), 'Paint resource');
  assertExactMembership(paintImageKeys, imageKeys, 'Image paint resource');
  assertExactMembership(paintChartKeys, chartKeys, 'Chart paint resource');
  assertExactMembership(paintMathKeys, drawingKeys, 'Math paint resource');
}

function sealLayoutSourceStoreWithBody(
  input: LayoutSourceStoreBaseInput,
  bodyLayoutInput: BodyLayoutInput,
): LayoutSourceStore {
  const blocks = createLayoutBlockRepository(input.blockRepository);
  validateBodyLayoutSources(bodyLayoutInput, blocks);
  sealPlainData(input.acquisitionFacts, 'layout source acquisition facts');
  sealPlainData(input.section, 'layout source section');
  sealPlainData(input.documentLayoutFacts, 'layout source document facts');
  sealPlainData(input.fonts, 'layout source font facts');
  sealPlainData(input.fontFamilyCharsets, 'layout source font charsets');
  sealPlainData(input.mathOccurrences, 'layout source math facts');
  sealPlainData(input.imageMetadata, 'layout source image facts');
  sealPlainData(input.paintDescriptors, 'layout source paint descriptors');
  if (input.fatalParse) sealPlainData(input.fatalParse, 'layout source fatal parse fact');
  for (const [label, value] of [
    ['block repository', blocks],
    ['body blocks', blocks.body],
    ['footnotes', blocks.footnotes],
    ['endnotes', blocks.endnotes],
    ['reserved note roots', blocks.reservedNoteRoots],
    ['acquisition facts', input.acquisitionFacts],
    ['paragraph facts', input.acquisitionFacts.paragraphs],
    ['table facts', input.acquisitionFacts.tables],
    ['section', input.section],
    ['document facts', input.documentLayoutFacts],
    ['font facts', input.fonts],
    ['math facts', input.mathOccurrences],
    ['image facts', input.imageMetadata],
    ['paint descriptors', input.paintDescriptors],
  ] as const) {
    if (!Object.isFrozen(value)) throw new TypeError(`Layout source ${label} must be sealed`);
  }
  // The model adapter seals only its complete canonical graph. Pull transport
  // drains through the terminal `complete` envelope before invoking that same
  // adapter (materializeDocumentPullAdapterSession / render worker). Progressive
  // pagination therefore cannot add a future anchor to this sealed source.
  let nativeUnitBodyBandHasFloatingSource = false;
  let rootParagraphOffSources: WeakSet<ParagraphLayoutSource> | undefined;
  let japaneseOffSources: WeakMap<ParagraphLayoutSource, boolean> | undefined;
  const paragraphBySource = new Map<string, LayoutParagraphAcquisitionFact>();
  for (const fact of input.acquisitionFacts.paragraphs) {
    assertExactOwnKeys(fact, [
      'source', 'publicAnchorBridges', 'numberingMarkerFallbackFontSizePt',
    ], 'Paragraph acquisition fact');
    const key = sourceKey(fact.source);
    if (paragraphBySource.has(key)) throw new TypeError(`Duplicate paragraph acquisition source: ${key}`);
    paragraphBySource.set(key, fact);
    const paragraph = blocks.resolve(fact.source);
    if (paragraph.type === 'paragraph' && paragraph.kinsoku === false
      && fact.source.story === 'body' && fact.source.storyInstance === 'body' && fact.source.path.length === 1) {
      (rootParagraphOffSources ??= new WeakSet()).add(paragraph);
    }
    if (paragraph.type === 'paragraph' && (paragraph.framePr !== undefined
      || fact.publicAnchorBridges.some(bridge => bridge !== null)
      || paragraph.runs.some(run => run.type === 'anchorHost'
        || ('anchorAcquisitionInput' in run && run.anchorAcquisitionInput !== undefined)))) {
      nativeUnitBodyBandHasFloatingSource = true;
    }
  }
  const tableSourceKeys = new Set<string>();
  const tableByIdentity = new WeakMap<TableLayoutSource, LayoutTableAcquisitionFact>();
  for (const fact of input.acquisitionFacts.tables) {
    assertExactOwnKeys(fact, ['source', 'input'], 'Table acquisition fact');
    const key = sourceKey(fact.source);
    if (tableSourceKeys.has(key)) throw new TypeError(`Duplicate table acquisition source: ${key}`);
    tableSourceKeys.add(key);
    const table = blocks.resolve(fact.source);
    if (table.type !== 'table') throw new TypeError('Table acquisition fact must identify a table');
    tableByIdentity.set(table, fact);
    if (!fact.input.format.ordinaryFlow || fact.input.format.positioning !== null) {
      nativeUnitBodyBandHasFloatingSource = true;
    }
  }
  for (const source of blocks.sources) {
    const block = blocks.resolve(source);
    const key = sourceKey(source);
    if (block.type === 'paragraph' && !paragraphBySource.has(key)) {
      throw new TypeError(`Missing paragraph acquisition source: ${key}`);
    }
    if (block.type === 'table' && !tableSourceKeys.has(key)) {
      throw new TypeError(`Missing table acquisition source: ${key}`);
    }
  }
  validateResourceManifests(
    blocks,
    input.acquisitionFacts,
    input.mathOccurrences,
    input.imageMetadata,
    input.paintDescriptors,
    bodyLayoutInput,
  );
  const numberingMarkers = new WeakMap<object, Map<number, NonNullable<ParagraphAcquisitionInput['numberingMarkerShapeInput']>>>();
  for (const fact of input.acquisitionFacts.paragraphs) {
    const paragraph = blocks.resolve(fact.source);
    if (paragraph.type !== 'paragraph') throw new TypeError('Paragraph acquisition fact must identify a paragraph');
    for (const run of paragraph.runs) {
      if (run.type !== 'shape' || run.textBoxInput?.kind !== 'complete') continue;
      let root: readonly LayoutStoryBlock[];
      try {
        root = blocks.storyRoot(run.textBoxInput.source);
      } catch (error) {
        throw new TypeError(`Missing complete text-box story source: ${sourceKey(run.textBoxInput.source)}`, { cause: error });
      }
      if (root.length !== run.textBoxInput.blockCount) {
        throw new TypeError(`Complete text-box block count mismatch: ${sourceKey(run.textBoxInput.source)}`);
      }
    }
    if (paragraph.numbering && paragraph.numberingMarkerShapeInput
      && fact.numberingMarkerFallbackFontSizePt !== null) {
      let byFallback = numberingMarkers.get(paragraph.numbering);
      if (!byFallback) {
        byFallback = new Map();
        numberingMarkers.set(paragraph.numbering, byFallback);
      }
      byFallback.set(fact.numberingMarkerFallbackFontSizePt, paragraph.numberingMarkerShapeInput);
    }
  }
  const projections = Object.freeze({
    numberingMarkerShapeInput(numbering, _fallbackFontSizePt) {
      const retained = numberingMarkers.get(numbering)?.get(_fallbackFontSizePt);
      if (retained) return retained;
      throw new Error('Unknown numbering marker acquisition input');
    },
    paragraphMarkShapeInput(paragraph) {
      return paragraph.paragraphMarkShapeInput;
    },
    tableSourceAcquisitionInput(table) {
      const fact = tableByIdentity.get(table);
      if (!fact) throw new Error('Unknown table acquisition input');
      return fact.input;
    },
    tableFormatInput(table) {
      const fact = tableByIdentity.get(table);
      if (!fact) throw new Error('Unknown table acquisition input');
      return fact.input.format;
    },
    effectiveTablePreferredWidthPt(table, availableWidthPt) {
      const fact = tableByIdentity.get(table);
      if (!fact) throw new Error('Unknown table acquisition input');
      return projectEffectiveTablePreferredWidthPt(fact.input, availableWidthPt);
    },
    tableColumnLayoutInput(table, availableWidthPt, intrinsicWidths, maximumWidthPt) {
      const fact = tableByIdentity.get(table);
      if (!fact) throw new Error('Unknown table acquisition input');
      return projectTableColumnLayoutInput(
        fact.input,
        availableWidthPt,
        (rowIndex, cellIndex, preferredWidth) => intrinsicWidths(table.rows[rowIndex]!.cells[cellIndex]!, preferredWidth),
        maximumWidthPt,
      );
    },
    tableParticipatesInOrdinaryFlow(table) {
      const fact = tableByIdentity.get(table);
      if (!fact) throw new Error('Unknown table acquisition input');
      return fact.input.format.ordinaryFlow;
    },
    paragraphAcquisitionInput(_paragraph, source) {
      const fact = paragraphBySource.get(sourceKey(source));
      if (!fact) throw new Error(`Unknown paragraph acquisition source: ${sourceKey(source)}`);
      const paragraph = blocks.resolve(source);
      if (paragraph.type !== 'paragraph') throw new Error(`Paragraph source kind mismatch: ${sourceKey(source)}`);
      return paragraph;
    },
  } satisfies BodyAcquisitionInputProjections);
  const acquisition = Object.freeze({
    acquisitionInputs: projections,
    effectiveTablePositioning(table) {
      const fact = tableByIdentity.get(table);
      if (!fact) throw new Error('Unknown table acquisition input');
      return fact.input.format.positioning === null ? null : (table.tblpPr ?? null);
    },
    publicAnchorBridge(source, runIndex) {
      const fact = paragraphBySource.get(sourceKey(source));
      if (!fact) throw new Error(`Unknown paragraph acquisition source: ${sourceKey(source)}`);
      if (!Number.isSafeInteger(runIndex) || runIndex < 0
        || runIndex >= fact.publicAnchorBridges.length) {
        throw new RangeError(`Unknown paragraph anchor bridge index: ${runIndex}`);
      }
      return fact.publicAnchorBridges[runIndex] ?? null;
    },
  } satisfies LayoutSourceAcquisition);
  const immutableNumberSet = (values: readonly number[]): Set<number> => {
    const retained = new Set(values);
    const view = Object.create(null) as Record<PropertyKey, unknown>;
    Object.defineProperties(view, {
      size: { get: () => retained.size },
      has: { value: (value: number) => retained.has(value) },
      entries: { value: () => retained.entries() },
      keys: { value: () => retained.keys() },
      values: { value: () => retained.values() },
      forEach: {
        value: (callback: (value: number, key: number, set: Set<number>) => void, thisArg?: unknown) => {
          retained.forEach((value) => callback.call(thisArg, value, value, view as unknown as Set<number>));
        },
      },
      [Symbol.iterator]: { value: () => retained[Symbol.iterator]() },
      [Symbol.toStringTag]: { value: 'Set' },
    });
    return Object.freeze(view) as unknown as Set<number>;
  };
  const { establishedKinsoku: establishedFacts, ...documentFacts } = input.documentLayoutFacts;
  const documentLayoutSettings: DocumentLayoutSettings = Object.freeze({
    ...documentFacts,
    // Complete canonical facts are sealed before pagination. Reuse the once-
    // owned float result; no prefix publication or additional document scan.
    ...(rootParagraphOffSources && !nativeUnitBodyBandHasFloatingSource ? {
      paragraphOffBodySource: (paragraph: ParagraphLayoutSource) => {
        if (!rootParagraphOffSources?.has(paragraph)) return false;
        japaneseOffSources ??= new WeakMap();
        const retained = japaneseOffSources.get(paragraph);
        if (retained !== undefined) return retained;
        const admitted = japaneseOffOrdinarySource(paragraph,
          documentFacts.compat.cjkClosingMarkHangProfile === 'mode15');
        japaneseOffSources.set(paragraph, admitted);
        return admitted;
      },
    } : {}),
    kinsoku: Object.freeze({
      enabled: input.documentLayoutFacts.kinsoku.enabled,
      lineStartForbidden: immutableNumberSet(input.documentLayoutFacts.kinsoku.lineStartForbidden),
      lineEndForbidden: immutableNumberSet(input.documentLayoutFacts.kinsoku.lineEndForbidden),
      ...(input.documentLayoutFacts.kinsoku.spacedLineStartForbidden ? {
        spacedLineStartForbidden: immutableNumberSet(input.documentLayoutFacts.kinsoku.spacedLineStartForbidden),
      } : {}),
      ...(input.documentLayoutFacts.kinsoku.spacedLineEndForbidden ? {
        spacedLineEndForbidden: immutableNumberSet(input.documentLayoutFacts.kinsoku.spacedLineEndForbidden),
      } : {}),
    }),
    ...(establishedFacts ? {
      establishedKinsoku: Object.freeze({
        ...establishedFacts,
        kinsoku: Object.freeze({
          enabled: establishedFacts.kinsoku.enabled,
          lineStartForbidden: immutableNumberSet(establishedFacts.kinsoku.lineStartForbidden),
          lineEndForbidden: immutableNumberSet(establishedFacts.kinsoku.lineEndForbidden),
        }),
      }),
    } : {}),
  });
  const store = Object.freeze({
    nativeUnitBodyBandHasFloatingSource,
    blocks,
    bodyLayoutInput,
    section: input.section,
    documentLayoutSettings,
    fonts: input.fonts,
    fontFamilyCharsets: input.fontFamilyCharsets,
    mathOccurrences: input.mathOccurrences,
    imageMetadata: input.imageMetadata,
    hasPaginationFields: input.hasPaginationFields,
    requiresDomVerticalGlyphLayout: input.requiresDomVerticalGlyphLayout,
    ...(input.carriesRunLanguage !== undefined ? { carriesRunLanguage: input.carriesRunLanguage } : {}),
    ...(input.referenceParagraphs ? { referenceParagraphs: input.referenceParagraphs } : {}),
    ...(input.bookmarkParagraphs ? { bookmarkParagraphs: input.bookmarkParagraphs } : {}),
    ...(input.styleReferences ? { styleReferences: input.styleReferences } : {}),
    fatalParse: input.fatalParse,
    acquisition,
    paintResources: indexSealedPaintResourceDescriptors(input.paintDescriptors),
  }) as LayoutSourceStore;
  layoutSourceStores.add(store);
  return store;
}

/** Model-free constructor: validates and seals builder-owned plain data in place. */
export function sealLayoutSourceStore(input: LayoutSourceStoreInput): LayoutSourceStore {
  const { bodyLayoutInput, ...base } = input;
  const retained = sealPlainData(bodyLayoutInput, 'layout source body input') as BodyLayoutInput;
  return sealLayoutSourceStoreWithBody(base, retained);
}

export interface LayoutBlockRepositoryInput {
  readonly body: readonly LayoutStoryBlock[];
  readonly stories: readonly Readonly<{
    source: SourceRef;
    body: readonly LayoutStoryBlock[];
  }>[];
  readonly footnotes: readonly LayoutStoryNote[];
  readonly endnotes: readonly LayoutStoryNote[];
  /** Closed reserved separator roots (`footnote`/`endnote` kinds,
   * `reserved:*` instances) and ordinary DOCX selected footnote story roots
   * (`selected:*`), registered once per document. */
  readonly reservedNoteStories?: readonly Readonly<{
    source: SourceRef;
    body: readonly LayoutStoryBlock[];
  }>[];
}

function storyKey(source: Pick<SourceRef, 'story' | 'storyInstance'>): string {
  return `${source.story}:${source.storyInstance}`;
}

/** Seal one source-addressable logical block repository. */
export function createLayoutBlockRepository(
  input: LayoutBlockRepositoryInput,
): LayoutBlockRepository {
  sealPlainData(input.body, 'layout source body blocks');
  sealPlainData(input.stories, 'layout source story blocks');
  sealPlainData(input.footnotes, 'layout source footnotes');
  sealPlainData(input.endnotes, 'layout source endnotes');
  const stories = new Map<string, readonly LayoutStoryBlock[]>();
  for (const { source, body } of input.stories) {
    if (source.path.length !== 0) throw new TypeError('Story repository roots require an empty source path');
    if (source.story !== 'header' && source.story !== 'footer' && source.story !== 'textbox') {
      throw new TypeError(`Unsupported repository story kind: ${source.story}`);
    }
    const key = storyKey(source);
    if (stories.has(key)) throw new TypeError(`Duplicate story source: ${key}`);
    stories.set(key, body);
  }
  const noteMap = (notes: readonly LayoutStoryNote[], kind: string): Map<string, readonly LayoutStoryBlock[]> => {
    const result = new Map<string, readonly LayoutStoryBlock[]>();
    for (const note of notes) {
      if (result.has(note.id)) throw new TypeError(`Duplicate ${kind} story source: ${note.id}`);
      // The reserved namespaces are closed: never shadow a numbered note body.
      if (isReservedNoteSeparatorInstance(note.id) || isSelectedNoteSeparatorInstance(note.id)) {
        throw new TypeError(`${kind} ${note.id} collides with a reserved note separator story`);
      }
      result.set(note.id, note.content);
    }
    return result;
  };
  const footnotes = noteMap(input.footnotes, 'footnote');
  const endnotes = noteMap(input.endnotes, 'endnote');
  const reservedInput = input.reservedNoteStories ?? [];
  sealPlainData(reservedInput, 'layout source reserved note stories');
  const reserved = new Map<string, readonly LayoutStoryBlock[]>();
  for (const { source, body } of reservedInput) {
    if (source.path.length !== 0 || (source.story !== 'footnote' && source.story !== 'endnote')
      || !(isReservedNoteSeparatorInstance(source.storyInstance)
        || isSelectedNoteSeparatorInstance(source.storyInstance))) {
      throw new TypeError(`Unsupported reserved note story source: ${storyKey(source)}`);
    }
    const key = storyKey(source);
    if (reserved.has(key)) throw new TypeError(`Duplicate reserved note story source: ${key}`);
    reserved.set(key, body);
  }
  const storyRoot = (source: SourceRef): readonly LayoutStoryBlock[] => {
    if (source.path.length !== 0) throw new Error('Story lookup requires a root-only source');
    if (source.story === 'body' && source.storyInstance === 'body') return input.body;
    const reservedBody = reserved.get(storyKey(source));
    if (reservedBody) return reservedBody;
    if (source.story === 'footnote') {
      const body = footnotes.get(source.storyInstance);
      if (body) return body;
    }
    if (source.story === 'endnote') {
      const body = endnotes.get(source.storyInstance);
      if (body) return body;
    }
    const body = stories.get(storyKey(source));
    if (body) return body;
    throw new Error(`Unknown ${source.story} story source: ${source.storyInstance}`);
  };
  const blocks = new Map<string, LayoutFlowBlock>();
  const indexedSources: SourceRef[] = [];
  const indexBody = (body: readonly LayoutStoryBlock[], root: SourceRef, prefix: number[] = []): void => {
    body.forEach((element, elementIndex) => {
      const path = [...prefix, elementIndex];
      if (element.type !== 'paragraph' && element.type !== 'table') return;
      const source = { ...root, path };
      const key = sourceKey(source);
      if (blocks.has(key)) throw new TypeError(`Duplicate block source: ${key}`);
      blocks.set(key, element as LayoutFlowBlock);
      indexedSources.push(Object.freeze({ ...source, path: Object.freeze([...path]) }));
      if (element.type === 'table') element.rows.forEach((row, rowIndex) => row.cells.forEach((cell, cellIndex) => {
        indexBody(cell.content as readonly LayoutStoryBlock[], root, [...path, rowIndex, cellIndex]);
      }));
    });
  };
  indexBody(input.body, { story: 'body', storyInstance: 'body', path: [] });
  for (const { source, body } of input.stories) indexBody(body, source);
  for (const note of input.footnotes) indexBody(note.content, { story: 'footnote', storyInstance: note.id, path: [] });
  for (const note of input.endnotes) indexBody(note.content, { story: 'endnote', storyInstance: note.id, path: [] });
  for (const { source, body } of reservedInput) indexBody(body, source);
  return Object.freeze({
    body: input.body,
    footnotes: input.footnotes,
    endnotes: input.endnotes,
    reservedNoteRoots: Object.freeze(reservedInput.map(({ source }) => source)),
    sources: Object.freeze(indexedSources),
    resolve(source: SourceRef) {
      const block = blocks.get(sourceKey(source));
      if (!block) throw new Error(`Unknown block source: ${sourceKey(source)}`);
      return block;
    },
    find: (source: SourceRef) => blocks.get(sourceKey(source)),
    storyRoot,
  });
}
