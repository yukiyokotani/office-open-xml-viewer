import type { CompatibilityRule, DeepReadonly } from './types.js';

function requireText(value: string, field: string): void {
  if (value.trim() === '') throw new Error(`CompatibilityRule.${field} must not be empty`);
}

/** Source-only evidence validation; production builds validate declarations and
 * emit frozen IDs via scripts/docx-compatibility-build.mjs. Rendering logic must
 * consume the ID, and must not depend on metadata or factory side effects. */
export function defineCompatibilityRule<const Rule extends CompatibilityRule>(
  rule: Rule,
): DeepReadonly<Rule> {
  requireText(rule.id, 'id');
  requireText(rule.description, 'description');
  if (!/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(rule.id)) {
    throw new Error('CompatibilityRule.id must be a stable kebab-case identifier');
  }
  if (rule.evidence.kind === 'microsoft-note') {
    requireText(rule.evidence.reference, 'evidence.reference');
    if (!/^\[MS-[A-Z0-9]+\] §§?\d/.test(rule.evidence.reference)) {
      throw new Error('CompatibilityRule.evidence.reference must identify a Microsoft specification section');
    }
  } else if (rule.evidence.kind === 'regression-test' || rule.evidence.kind === 'library-policy') {
    requireText(rule.evidence.reference, 'evidence.reference');
    if (!/^packages\/docx\/src\/.+\.(?:test|spec)\.tsx?#[^#]+$/.test(
      rule.evidence.reference,
    )) {
      throw new Error('CompatibilityRule.evidence.reference must use DOCX path#test-title');
    }
  } else {
    requireText(rule.evidence.syntheticFixtureId, 'evidence.syntheticFixtureId');
    requireText(rule.evidence.application, 'evidence.application');
    requireText(rule.evidence.version, 'evidence.version');
    requireText(rule.evidence.platform, 'evidence.platform');
    if (!/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(rule.evidence.syntheticFixtureId)) {
      throw new Error('CompatibilityRule.evidence.syntheticFixtureId must be kebab-case');
    }
  }
  Object.freeze(rule.evidence);
  return Object.freeze(rule) as DeepReadonly<Rule>;
}

export const WORD_SECTION_BTLR_TBRL_PAGE_FRAME = defineCompatibilityRule({
  id: 'word-section-btlr-tbrl-page-frame',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/layout/coordinate-space.test.ts#maps Transitional text direction %s to %s',
  },
  description: 'Issue #988 comment 4950296007 records that, unlike the normative ECMA-376 Part 4 §14.11.7 equivalence to lr, Word uses the tbRl page frame for section-level btLr; this rule covers only the page frame, while glyph orientation is paint-owned. Evidence (observed Office behaviour): Word output adjudicated in issue #988 and PR #996; [MS-OI29500] §2.1.558(b) states that Word ignores section-level btLr but not the tbRl mapping.',
});

export const WORD_PAGE_ANCHORED_TABLE_TEXT_AREA_MOVE = defineCompatibilityRule({
  id: 'word-page-anchored-table-text-area-move',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-1902-page-anchored-tables',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'A page- or margin-anchored floating table whose box ends below the bottom margin, or that tblOverlap="never" displacement set above the top margin, moves to the next page with the flow after it, where its authored position applies; when nothing precedes it in its region it stays. Its box is clamped only to the page edges, not to the margin band. Evidence: issue #1902 Windows controls with a full-width table at y=149pt ending at 700/737 (kept) and 740/760/790/800pt (moved; 800 clamped to the page bottom) after a paragraph, the same table first on the page (kept, clamped), margin-anchored ends 737/760pt, and a never-displaced table set at y=29pt (moved). The overlap-permitted collision deferral this replaces (word-page-anchored-table-collision-deferral) did not occur in any control.',
});

export const WORD_NEVER_TABLE_PAGE_DISPLACEMENT = defineCompatibilityRule({
  id: 'word-never-table-page-displacement',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-1902-page-anchored-tables',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'A floating table that must avoid another (§17.4.56 tblOverlap="never" on either) moves right, then down; when that leaves the page it sits directly above the tables it meets, and when that leaves the page too it keeps its authored position. Evidence: issue #1902 Windows controls with a full-width never table at y=98pt over a 72pt table at y=149pt (moved below), over a table reaching y=779pt (72pt table set above it; 120pt table set above the top margin and moved by word-page-anchored-table-text-area-move; 160pt table kept at y=98pt).',
});

export const WORD_PAGE_TABLE_LATER_YIELDS = defineCompatibilityRule({
  id: 'word-page-table-later-yields',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-1902-page-anchored-tables',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'When placing page-positioned tables oscillates between pages, the later table in source order moves to the later page and the earlier one keeps its page, as Word lays tables out in document order. Evidence: issue #1902 Windows controls (a page-anchored table whose exclusion would push its own preceding text off the page moves to the next page with it) and a corpus document whose second full-width page-anchored table leaves the first on page 1.',
});

export const WORD_EMPTY_MARK_FLOAT_SIDE_GAP = defineCompatibilityRule({
  id: 'word-empty-mark-float-side-gap',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/float-line-start-one-inch.test.ts#keeps an anchor-host metric-only line on the paragraph-mark threshold',
  },
  description: 'An empty or anchor-only paragraph-mark line may start beside a frame or floating table (word-square-wrap-gap covers drawings) when the available side gap can hold the paragraph mark em; Word controls also admit visible text by its next atom, rather than a universal width. Evidence (observed Office behaviour): issue #676 / PR #696 and PR #1035; the issue #1670 controls of word-float-gap-flow (Word 16.113.2 macOS, Windows Word 16.0.20430) cover the empty-mark threshold.',
});

export function wordEmptyMarkMinimumStartWidthPx(
  paragraphMarkEmPt: number,
  scale: number,
): number {
  return paragraphMarkEmPt * scale;
}

export const WORD_SQUARE_WRAP_GAP = defineCompatibilityRule({
  id: 'word-square-wrap-gap',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-square-wrap-gap',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Which free gap beside a drawing with square wrapping holds a line. (1) In every mode a gap between two drawings, or a drawing and the column\'s edge, holds a line only from 18pt on: at 17.5pt an empty paragraph and a one-letter word go below the picture, at 18pt they stand in the gap, before, after and between pictures, for marks of 8, 11 and 24pt, on and off an 18pt lines grid. The gap is measured in the column, not between the paragraph\'s indents: a 20pt gap still holds the mark of a paragraph indented into it by 5 to 15pt, whatever is left, and before mode 15 also of one indented past it by up to 100pt. (2) From mode 15 the gap holds the line only when its first word fits; else the line goes directly below the picture. (3) Before mode 15 (12 and 14 measured; see word-overlong-head-after-anchor for an omitted mode; 11 is taken with them) the only such gap of the column holds the line whatever the word needs, and the word is broken in it: "abcd" takes 2 lines and "abcdefghij" 3 in a 20pt gap. A line without width in the gap takes one character: at the gap\'s start where the far indent ends before the gap, and where the text starts when the left, first-line or hanging indent or the number leads past the gap, over the picture (left indents of 0 to 120pt beside 20, 36, 60 and 100pt gaps: "abcdef" with 36pt in a 20pt gap has a to e at 36pt on five lines and the rest below the picture). With two or more such gaps a word that fits none is not broken: the line moves down by whole line heights until the word fits (80.5pt = 13.43 + 5 lines, past a picture that ends at 73.4pt). The anchor may be in the same, an earlier or a page-anchored paragraph. (4) Not so in a paragraph with w:keepLines, own or from its style, unless it is the first of its page or column (modes 12, 14 and unset, gaps of 24 and 40pt): Word keeps the word whole below the picture. In the first paragraph of a page, after a break or by flow, and of a second column, the word is broken as in (3); a paragraph after an empty one is not the first. w:keepNext, widow control, the alignment and the picture\'s distances change nothing, and a built-in heading style counts by its w:keepLines. Known to differ: Word moves such a paragraph as a whole and by whole line heights (13.4 + 5 lines, past a picture that ends at 73.4pt), also earlier words, a first line above the picture and words that fit a 24pt gap; here only the word that does not fit goes, directly below the picture. From which width on Word uses the gap is not measured (a 150pt gap between several pictures holds such paragraphs). In a first paragraph whose second line is the first beside the picture Word keeps the word whole too; here it is broken. Table cells and text boxes are not measured with w:keepLines and keep the word whole. Windows Word controls, one property each. Not covered: frames and floating tables and tight and through contours keep the first word\'s or the mark\'s width as the least gap; an inline object wider than the gap goes below in every mode. The same lines stand in right-to-left paragraphs (Hebrew and Latin), table cells and two columns of modes 12 and 14, and in cells, columns and text boxes of mode 15; footnotes fit words in both modes. Not measured, and left as they were: a paragraph with a tab, and headers and footers before mode 15 (Word does not wrap the text of a mode 14 header around a square picture at all); vertical sections and text boxes before mode 15 follow (3) unmeasured. Known to differ: mode 15 paragraphs of 12pt and less, and an empty mode 15 paragraph whose indent is the gap\'s width, which Word keeps in the gap.',
});

/** WORD_SQUARE_WRAP_GAP: the least width of a gap that holds a line, between
 * two drawings or a drawing and the column's edge. */
export const WORD_SQUARE_WRAP_LEAST_GAP_PT = 18;

export const WORD_FLOAT_GAP_FLOW = defineCompatibilityRule({
  id: 'word-float-gap-flow',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'float-gap-continuation',
    application: 'Microsoft Word', version: '16.113.2', platform: 'macOS 27.0' },
  description: 'Issue #1670 controlled exports in modes 14 and 15 fill successive gaps on one baseline in paragraph reading order, then restart at the leading gap of the next baseline. Two/three-gap square and rectangular tight/through controls, left/right/largest restrictions, 20–100pt gaps, 10/20pt text, alignment, indents, padding, empty marks and Hebrew RTL establish atom-fit admission, including 40pt gaps. An unbroken Latin word too wide for every gap moves below the object (word-square-wrap-gap: not with a single gap before mode 15). These controls supersede the one-inch inference from issue #676. Geometry remains fail-closed on non-finite input and unavailable polygon contours; emergency splitting is retained in a full paragraph band. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

/** ECMA-376 §21.1.2.1.1 names lIns/tIns/rIns/bIns by the edges of the text
 * rectangle; this rule records that a quarter-turned text body keeps them on
 * those physical edges. */
export const WORD_TEXT_BOX_PHYSICAL_INSETS = defineCompatibilityRule({
  id: 'word-text-box-physical-insets',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'text-box-vertical-insets',
    application: 'Microsoft Word', version: '16.0.20527', platform: 'Windows' },
  description: 'Windows Word 16.0.20527 controls: page-anchored 180x260pt wps text boxes (12pt Latin labels, 30 justified MS Mincho characters, Latin words) with bodyPr vert horz/vert/eaVert/vert270/wordArtVert, insets omitted, explicit 91440/45720, asymmetric l10 t20 r30 b40pt and zero, noAutofit and spAutoFit, compatibility mode omitted and 15, plus inline 200x300pt vert/eaVert/vert270 boxes. Every inset stays on its physical edge: a vert/eaVert line starts tIns below the top and ends bIns above the bottom (asymmetric: 200pt lines, first column rIns inside the right edge); a vert270 line starts bIns above the bottom (first column lIns inside the left edge); wordArtVert columns start lIns inside the left edge with lines from tIns; the inline 300pt boxes set 292.8pt lines. spAutoFit resizes a vertical box across its columns (the width, keeping its left edge) to the columns plus lIns and rIns. mongolianVert and VML-only layout-flow boxes were not measured separately; VML fallbacks carry the same bodyPr semantics. The insets start at the inner edge of a painted outline (issue #2069 controls: zero-inset and default-inset horizontal boxes, outline none/0.5/1/2/4pt, exact-fit justified and left CJK and Courier New lines, modes omitted and 15): every edge of the text rectangle moves in by half the outline width, so an exact-fit line wraps until the box is one outline width wider, and the first line starts half an outline width right of and below the inset corner. Without an outline an exact-fit line fits. A legacy VML v:textbox keeps the bare insets (sample-11: the text of a VML callout does not move with its outline, while that of a WPS callout in the same document does).',
});

/** Word for Mac issue #1668 controls (527 cases including horizontal twins):
 * both stacked WordArt values use continuous clockwise sideways Latin with
 * ordinary horizontal advances, upright East Asian/emoji clusters, and left-to-right
 * columns. Sizes 12–48 pt, face/style and character sweeps, wrapping, spacing,
 * anchors, transforms and split graphemes showed no direction-mode exception.
 * This is host compatibility, not ECMA-376 §20.1.10.83's stacked-letter rule.
 * Reuse the existing mixed-orientation vertical pipeline; native glyph metrics
 * and vertical glyph designs remain the text service's responsibility.
 */
export function wordTextBoxVerticalMode(
  value: string | null | undefined,
): 'vert' | 'vert270' | 'eaVert' | 'mongolianVert' | undefined {
  if (value === 'wordArtVert' || value === 'wordArtVertRtl') return 'mongolianVert';
  return value === 'vert' || value === 'vert270' || value === 'eaVert' || value === 'mongolianVert'
    ? value : undefined;
}
