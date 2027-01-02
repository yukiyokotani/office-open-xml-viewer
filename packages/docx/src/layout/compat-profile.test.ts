import { describe, expect, it } from 'vitest';
import {
  DEFAULT_DOCX_COMPAT_PROFILE,
  buildDocxCompatProfile,
  createDocxCompatProfileKey,
  type DocxCompatSettingsInput,
} from './compat-profile.js';
import { wordContinuousSectionMayShareFootnotePage } from './body-pagination-compatibility.js';
import { wordCjkClosingMarkHang } from './line-compatibility.js';

// Modes Word writes (11, 12, 14, 15), an omitted mode, and out-of-range values
// that a document may still author.
const MODES = [undefined, 0, 9, 11, 12, 13, 14, 15, 16] as const;
const INDENT_FLAGS = ['doNotSuppressIndentation', 'ww11IndentRules',
  'doNotUseIndentAsNumberingTabStop', 'noTabHangInd'] as const;

// The gate expressions each layout site evaluated before the profile existed;
// the profile must reproduce them for every input.
function previousGates(s: DocxCompatSettingsInput) {
  const mode = s.compatibilityMode;
  return {
    latinInterwordXavgFloor: (mode === undefined || mode < 15) && s.__eastAsianDefaultFont === true,
    pageWideFootnoteArea: mode === 15,
    rowStaysAboveFootnoteStart: mode === 15 && s.__plainTableRowPagination !== true,
    keptRowsLeaveHeading: mode === 15 && s.__plainTableRowPagination !== true,
    dropCapMovesWithParagraph: (mode !== undefined && mode >= 15) || s.__plainTableRowPagination === true,
    // Word's rules, off for a model that is not a Word document.
    rowMinimumInsideCellMargins: s.__plainTableRowPagination !== true,
    wordFootnotePageEnds: s.__plainTableRowPagination !== true,
    spaceAfterAboveFootnotes: s.__plainTableRowPagination === true ? 'none' : mode === 15 ? 'page' : 'own',
    footnotesOfLineWait: mode !== 15 && s.__plainTableRowPagination !== true,
    keepNextSplit: s.__plainTableRowPagination === true ? 'none' : mode === 15 ? 'last-lines' : 'overflow',
    pageWideEndnoteArea: mode === 15,
    perColumnFootnoteBands: s.__footnoteColumnBands === true || (mode !== undefined && mode < 15),
    headerFooterDisplayedExtent: s.__wholeHeaderFooterStories === true ? 'whole-story'
      : mode === undefined || mode < 15 ? 'pre-mode15' : 'mode15',
    storyNarrowedBandRowFirstUnit: s.__wholeHeaderFooterStories !== true && (mode === undefined || mode < 15),
    headerFooterTextWrapsTables: s.__wholeHeaderFooterStories === true || (mode !== undefined && mode >= 15),
    headerTextOverDrawings: s.__wholeHeaderFooterStories === true ? 'every'
      : mode !== undefined && mode >= 15 ? 'none' : 'before-mode15',
    textLeavesCoveredColumn: mode !== undefined && mode >= 15,
    continuousSectionKeepsFootnotePage: mode === 15,
    footnoteLayoutLikeWW8: s.footnoteLayoutLikeWW8 === true,
    pageBreakBeforeSuppressesTopSpacing: mode === 15,
    additiveParagraphGap: s.doNotUseHtmlParagraphAutoSpacing === true,
    leadingColumnBreakLine: mode === 15,
    tableOriginMeasuredMode: mode === 11 || mode === 12 || mode === 14 || mode === 15,
    tableOriginPlacementMode: mode === undefined || mode === 11 || mode === 12 || mode === 14 || mode === 15,
    tableMode15Geometry: mode === 15,
    positionedTableMarginHang: mode !== 15 && s.__plainTableRowPagination !== true,
    autofitLeadingIndentBandMode: mode === undefined || mode === 14 || mode === 15,
    autofitOuterMarginsHangOutsideBand: mode === undefined || mode === 14,
    textMarkerKeepsBodyDescent: mode == null || mode === 11 || mode === 12 || mode === 14 || mode === 15,
    textMarkerFirstLineUnionMode15: mode === 15,
    numberedWindowFrame: (mode === undefined || mode === 12 || mode === 14)
      && s.doNotSuppressIndentation !== true && s.ww11IndentRules !== true
      && s.doNotUseIndentAsNumberingTabStop !== true && s.noTabHangInd !== true,
    specifiedTextLineBoxMode: mode === 14 || mode === 15,
    specifiedTextLineBoxMode15: mode === 15,
    inlinePictureAutoLeading: mode === 15,
    inlinePictureLeastLine: mode === 15 ? 'run' : 'mark',
    gridEdgeBesideFloatKeepsRelief: mode === 15,
    hostFloatBottomMarginDeferral: mode === 15,
    wrappingFloatsTop: s.__plainTableRowPagination === true ? 'none'
      : mode === undefined || mode < 15 ? 'page' : 'margin',
    wrappingFloatsStayOnPage: s.__plainTableRowPagination === true ? 'none'
      : mode === undefined || mode < 15 ? 'every-section' : 'vertical-section',
    hostAnchorLineDeferral: s.__plainTableRowPagination === true ? 'none'
      : mode === undefined || mode < 15 ? 'paragraph' : 'line',
    pageAnchoredTableCut: s.__plainTableRowPagination === true ? (s.__pageTablesPassMargin === true ? 'page' : 'margin') : 'none',
    neverTableSearch: s.__plainTableRowPagination === true ? 'below' : mode === 15 ? 'text-area' : mode === 12 || mode === 14 ? 'beside' : 'page',
    textTableMovesEarlierLines: true,
    marginTablePlacedAfterBalance: mode === 15,
    spaceBeforeFollowsFloatPush: mode === undefined || mode === 11 || mode === 12 || mode === 14 || mode === 15,
    gridLineWrapBandExcludesTrailingLeading: mode === 15,
    lineEndJustificationBeforeMode15: mode !== 15,
    justifiesWordSpacesOnly: false,
    keepsKoreanWords: s.__plainTableRowPagination !== true,
    eastAsianDefaultFont: s.__eastAsianDefaultFont === true,
    thaiDistributeProportionalSpread: (mode ?? 0) < 15,
    kashidaLineFitMode15: mode === 15,
    justifiedInterwordCompression: mode === 15,
    cellAnchorsAlwaysInCell: mode === 15 && s.__plainTableRowPagination !== true,
    mode14TightAnchor: mode === 14,
    mode14ColumnLineStartOrigin: mode === 14,
    throughWrapStepsLines: mode === 15,
    paragraphBorderBoxSplitsOnEdgeChange: mode === 15,
    tabDisplacedReadingFrame: mode === undefined || mode < 15,
    compressedSpaceLineFitMode: mode !== undefined && mode < 15,
    firstOwnerClosingPairAdvance: ([undefined, 11, 12, 14, 15] as (number | undefined)[]).includes(mode),
    closedPairSurvivesLineEnd: mode === undefined || mode < 15,
    runDirectionUnauthored: false,
    gridCountsLineBoxes: false,
    gridRightIndentPitchAlignment: mode === undefined || mode < 15,
    snapToCharsCellsFillWidth: mode === 15,
    paragraphOffJapaneseLineEdges: mode === undefined || mode === 11 || mode === 12 || mode === 14 || mode === 15,
    paragraphOffThaiLineEdges: !(mode !== undefined && mode !== 11 && mode !== 12 && mode !== 14),
    leavesOutLineGap: false,
    adjustLineHeightInTable: s.adjustLineHeightInTable === true,
    useFeLayout: s.useFeLayout === true,
    balanceSingleByteDoubleByteWidth: s.balanceSingleByteDoubleByteWidth === true,
    characterSpacingKeepsPunctuationCells: mode !== undefined && mode >= 15,
    lineWrapLikeWord6: s.lineWrapLikeWord6 === true,
    enableOpenTypeFeatures: s.enableOpenTypeFeatures === true,
    ulTrailSpace: s.ulTrailSpace === true,
    doNotExpandShiftReturn: s.doNotExpandShiftReturn === true,
    doNotSuppressIndentation: s.doNotSuppressIndentation === true,
    ww11IndentRules: s.ww11IndentRules === true,
    doNotUseIndentAsNumberingTabStop: s.doNotUseIndentAsNumberingTabStop === true && !(mode !== undefined && mode >= 15),
    noTabHangInd: s.noTabHangInd === true,
    sectionMarkDrawingsJoinNext: mode === undefined || mode < 15,
    loneSectionMarkCollapses: mode === undefined || [12, 14, 15].includes(mode),
    sectionMarkBelowTableKeepsLine: mode === 15,
    // The OpenDocument reader's models only, never a Word document's.
    sectionEndKeepsEmptyParagraph: false,
  };
}

function previousClosingMarkHang(
  alignment: string, insideTableCell: boolean, paragraphKinsokuOff: boolean,
  mode: number | undefined, documentKinsokuEnabled: boolean, bounded: boolean,
) {
  if (bounded && paragraphKinsokuOff && documentKinsokuEnabled) {
    if (mode === 15) return 'none';
    if ((mode === undefined || mode === 11 || mode === 12 || mode === 14)
      && (alignment === 'left' || alignment === 'both' || alignment === 'justify' || alignment === 'distribute')) {
      return 'one-from-fitting-prefix';
    }
  }
  const measuredOnProfile = mode === undefined || mode === 11 || mode === 12 || mode === 14 || mode === 15;
  if (documentKinsokuEnabled && !paragraphKinsokuOff && measuredOnProfile
    && (alignment === 'left' || alignment === 'start' || alignment === 'center'
      || alignment === 'right' || alignment === 'end')) {
    return insideTableCell || mode === 15 ? 'none' : 'one';
  }
  switch (alignment) {
    case 'lowKashida': case 'mediumKashida': case 'highKashida': case 'thaiDistribute':
      return 'none';
    case 'left': case 'start': case 'both': case 'justify': case 'distribute':
      return insideTableCell ? 'none' : 'one';
    default:
      return undefined;
  }
}

function* settingsCases(): Generator<DocxCompatSettingsInput> {
  for (const compatibilityMode of MODES) {
    for (const flag of [undefined, ...INDENT_FLAGS]) {
      for (const enableOpenTypeFeatures of [undefined, false, true]) {
        for (const lineWrapLikeWord6 of [undefined, true]) {
          for (const shared of [false, true]) {
            yield {
              compatibilityMode,
              ...(flag ? { [flag]: true } : {}),
              enableOpenTypeFeatures,
              lineWrapLikeWord6,
              ...(shared ? {
                __eastAsianDefaultFont: true, footnoteLayoutLikeWW8: true, __footnoteColumnBands: true, __wholeHeaderFooterStories: true, adjustLineHeightInTable: true,
                useFeLayout: true, balanceSingleByteDoubleByteWidth: true, ulTrailSpace: true,
                doNotExpandShiftReturn: true, doNotUseHtmlParagraphAutoSpacing: true,
              } : {}),
            };
          }
        }
      }
    }
  }
}

describe('DocxCompatProfile', () => {
  it('reproduces every previous gate expression', () => {
    for (const settings of settingsCases()) {
      const profile = buildDocxCompatProfile(settings);
      const {
        cjkClosingMarkHangProfile: _hang,
        verticalExactLineAxisMode15: _verticalExactLineAxis,
        latinLineEndMarksInside, dashLineBreaks, overBandCantSplitRow, overBandHeaderRowMoves, repeatedHeaderRowAdmission, nestedTableHeaderRows,
        repeatedHeaderRowFields, overBandExactRow, overBandCellUnit, squareWrapGap, rotatedTextSizesTable,
        ...booleans
      } = profile;
      const mode = settings.compatibilityMode;
      expect(overBandCantSplitRow, JSON.stringify(settings))
        .toBe(mode === undefined || mode < 15 ? 'whole' : 'continue');
      expect(overBandHeaderRowMoves, JSON.stringify(settings)).toBe(true);
      expect(repeatedHeaderRowAdmission, JSON.stringify(settings))
        .toBe(mode === undefined ? 'whole-row' : mode < 15 ? 'header-rows' : 'next-unit');
      expect(overBandExactRow, JSON.stringify(settings))
        .toBe(mode === undefined || mode < 15 ? 'band-clip' : 'unclipped');
      // Measured with mode 15 only (no compatibilityMode: a follow-up).
      expect(overBandCellUnit, JSON.stringify(settings))
        .toBe(mode === 15 ? 'unclipped' : 'clip');
      expect(squareWrapGap, JSON.stringify(settings)).toBe(mode === undefined || mode < 15 ? 'sole' : 'least');
      expect(nestedTableHeaderRows, JSON.stringify(settings)).toBe('once');
      // Measured in modes 14 and 15; mode 11 is the DOC reader's.
      expect(rotatedTextSizesTable, JSON.stringify(settings)).toBe(mode === 11);
      expect(repeatedHeaderRowFields, JSON.stringify(settings)).toBe('first-occurrence');
      // The producer setting of a model that is not a Word document keeps
      // the table row rules off in every mode.
      const plain = buildDocxCompatProfile({ ...settings, __plainTableRowPagination: true });
      expect([
        plain.overBandCantSplitRow, plain.repeatedHeaderRowAdmission, plain.nestedTableHeaderRows,
        plain.repeatedHeaderRowFields, plain.overBandExactRow, plain.overBandCellUnit, plain.squareWrapGap,
        plain.rotatedTextSizesTable, plain.overBandHeaderRowMoves,
      ]).toEqual(['continue', 'header-rows', 'repeat', 'each-page', 'plain', 'clip', 'fit', true, false]);
      expect([plain.rowMinimumInsideCellMargins, plain.wordFootnotePageEnds]).toEqual([false, false]);
      expect(plain.keepsKoreanWords).toBe(false);
      expect(plain.spaceBeforeFollowsFloatPush).toBe([11, 12, 14, 15].includes(mode ?? 0));
      expect(plain.sectionEndKeepsEmptyParagraph).toBe(true);
      expect(latinLineEndMarksInside, JSON.stringify(settings))
        .toBe(mode === 15 || mode === 16 ? 'paragraphs'
          : (mode ?? 0) < 15 && settings.__eastAsianDefaultFont !== true ? 'everywhere' : mode === 14 ? 'cells' : 'none');
      expect(dashLineBreaks, JSON.stringify(settings)).toBe('all');
      for (const characterSpacingControl of ['compressPunctuation', 'compressPunctuationAndJapaneseKana', 'doNotCompress']) {
        expect(buildDocxCompatProfile({ ...settings, characterSpacingControl }).dashLineBreaks, JSON.stringify(settings))
          .toBe(characterSpacingControl === 'doNotCompress' || (mode ?? 0) >= 15 ? 'all' : mode === 14 ? 'en-dash' : 'none');
        expect(buildDocxCompatProfile({ ...settings, characterSpacingControl, __plainTableRowPagination: true }).dashLineBreaks)
          .toBe('uax14');
      }
      expect(booleans, JSON.stringify(settings)).toEqual(previousGates(settings));
      expect(Object.isFrozen(profile)).toBe(true);
      for (const hasColumnBands of [false, true]) {
        expect(wordContinuousSectionMayShareFootnotePage(profile, hasColumnBands))
          .toBe(settings.compatibilityMode === 15
            || (settings.footnoteLayoutLikeWW8 === true && !hasColumnBands));
      }
    }
  });

  it('leaves out the line gap under w:noLeading before mode 15', () => {
    const leaves = (settings: DocxCompatSettingsInput) => buildDocxCompatProfile(settings).leavesOutLineGap;
    for (const compatibilityMode of [undefined, 11, 12, 14]) {
      expect(leaves({ compatibilityMode, __noLeading: true })).toBe(true);
      expect(leaves({ compatibilityMode })).toBe(false);
    }
    expect(leaves({ compatibilityMode: 15, __noLeading: true })).toBe(false);
  });

  it('gives a Latin line end its room before mode 15 with an East Asian default font or w:wpJustification', () => {
    const room = (settings: DocxCompatSettingsInput) => {
      const { latinInterwordXavgFloor, latinLineEndMarksInside } = buildDocxCompatProfile(settings);
      return [latinInterwordXavgFloor, latinLineEndMarksInside];
    };
    for (const compatibilityMode of [undefined, 11, 12]) {
      expect(room({ compatibilityMode })).toEqual([false, 'everywhere']);
      expect(room({ compatibilityMode, __eastAsianDefaultFont: true })).toEqual([true, 'none']);
      expect(room({ compatibilityMode, __wpJustification: true })).toEqual([true, 'none']);
    }
    for (const setting of ['__eastAsianDefaultFont', '__wpJustification']) {
      expect(room({ compatibilityMode: 15, [setting]: true })).toEqual([false, 'paragraphs']);
    }
    expect(room({ __plainTableRowPagination: true })).toEqual([false, 'none']);
  });

  it('reproduces the previous closing-mark hang policy', () => {
    const alignments = ['left', 'start', 'center', 'right', 'end', 'both', 'justify', 'distribute',
      'lowKashida', 'thaiDistribute', 'other'];
    for (const mode of MODES) {
      const { cjkClosingMarkHangProfile } = buildDocxCompatProfile({ compatibilityMode: mode });
      for (const alignment of alignments) {
        for (const insideTableCell of [false, true]) {
          for (const paragraphOff of [false, true]) {
            for (const documentOn of [false, true]) {
              for (const bounded of [false, true]) {
                expect(wordCjkClosingMarkHang(alignment, true, insideTableCell, paragraphOff,
                  cjkClosingMarkHangProfile, documentOn, bounded))
                  .toBe(previousClosingMarkHang(alignment, insideTableCell, paragraphOff, mode, documentOn, bounded));
              }
            }
          }
        }
      }
    }
  });

  it('treats a document without settings as an omitted compatibilityMode', () => {
    expect(DEFAULT_DOCX_COMPAT_PROFILE).toEqual(buildDocxCompatProfile({}));
    expect(DEFAULT_DOCX_COMPAT_PROFILE).toEqual(buildDocxCompatProfile(undefined));
  });

  it('keys equal profiles equally and distinct profiles distinctly', () => {
    const docxCompatProfileKey = createDocxCompatProfileKey();
    expect(docxCompatProfileKey(buildDocxCompatProfile({ compatibilityMode: 15 })))
      .toBe(docxCompatProfileKey(buildDocxCompatProfile({ compatibilityMode: 15 })));
    expect(docxCompatProfileKey(buildDocxCompatProfile({ compatibilityMode: 15 })))
      .not.toBe(docxCompatProfileKey(buildDocxCompatProfile({ compatibilityMode: 14 })));
    const nextKey = createDocxCompatProfileKey();
    expect(nextKey(DEFAULT_DOCX_COMPAT_PROFILE)).toBe(0);
    expect(docxCompatProfileKey(buildDocxCompatProfile({ ulTrailSpace: true })))
      .not.toBe(docxCompatProfileKey(DEFAULT_DOCX_COMPAT_PROFILE));
  });
});
