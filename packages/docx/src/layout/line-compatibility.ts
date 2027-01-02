import { isCjkBreakChar, lineBreakClass, resolveKinsokuRules, resolveWordKinsokuRules, wordKinsokuLanguage, type KinsokuRules } from '@silurus/ooxml-core';
import { defineCompatibilityRule } from './compatibility.js';
import type { DashLineBreaks, DocxCompatProfile } from './compat-profile.js';
import { OFFICE_FAR_EAST_SINGLE_LINE_FACTOR, officeOpenTypeAutoLineRatios } from '@silurus/ooxml-core/internal/office-auto-line';
import type { OpenTypeLineMetrics, ResolvedFontMetric } from '@silurus/ooxml-core';
import type { DocSettings, LineSpacing, TabStop } from '../types.js';
import type { ParagraphLayoutSource } from './text.js';

export const WORD_STORY_BREAK_LINE_ADVANCE = defineCompatibilityRule({
  id: 'word-story-break-line-advance',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-086-story-breaks',
    application: 'Microsoft Word',
    version: '16',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.3.1 defines page and column breaks for the main document flow and does not say what one does inside a header or note, and [MS-OI29500] has no note on br. In a header or footnote paragraph Word adds no page or column for such a break but ends the line at it, as a textWrapping break does; the parser (StoryFlow::Fixed breaks_end_lines) turns the break into a textWrapping break there. Evidence: public corpus specimen docx-086 (issue #2274), Word for Windows and Word for Mac PDF exports, both pages: the header paragraph "Header text" + page break + column break, with exact 12pt lines and no text after the breaks, puts the next paragraph 36pt (three lines) below the first line, and the footnote "Note text" + page break + column break + "and after the breaks" puts its second text line 24pt (two lines) below the first. Unmeasured, and kept as ignored characters: footers (the docx-086 footer is missing from both PDFs), endnotes, framed paragraphs (§17.18.4 ignores page breaks in frames), table cells and text boxes. Also unmeasured: the height of the empty line with mixed font sizes or auto line spacing.',
});

export const WORD_EQUATION_LINE_BOX = defineCompatibilityRule({
  id: 'word-equation-line-box',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-024-equations',
    application: 'Microsoft Word',
    version: '16',
    platform: 'Windows',
  },
  description: 'ECMA-376 §22.1 does not size the line of an equation. Word makes it from the ink: MathLeading of the math font (OpenType MATH table: white space between formulas, for ink above the ascender) above it, nothing below it, and at least the line of that font. An automatic multiple applies to the line of the font, and the rest of a taller equation is added once, as for a run moved by w:position (WORD_POSITIONED_RUN_LINE_BOX) and an inline picture. Evidence: Windows Word PDFs of public specimen docx-024 and of a document with shaded table rows, both in Cambria Math (MathLeading 0.1465em, line 1.172em). At 12pt, 17 rows of fractions, limits, integrals, delimiters and arrays leave 1.5 to 1.85pt above the ink and 0 to 0.08pt below it, radicals 0.78pt more (RadicalExtraAscender), and short equations take 14.07pt; docx-024 with 9pt control characters leaves 1.2 to 1.4pt. At 1.5 lines, equations of 27.0, 27.1 and 30.0pt take 34.0, 34.3 and 36.9pt: 7.0pt more, half a line of the font. Library scope: the em is that of the equation, not of its control characters; other multiples and lines that mix text and equations were not measured.',
});

export const WORD_EQUATION_MANUAL_BREAK = defineCompatibilityRule({
  id: 'word-equation-manual-break',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'math-word-wide',
    application: 'Microsoft Word',
    version: '16',
    platform: 'Windows',
  },
  description: 'ECMA-376 §22.1.2.15 m:brk breaks a line before an operator, and m:alnAt names the operator to align with. Word keeps a display equation that fits its paragraph or cell on one line. A wider one breaks there, and each further line starts at m:wrapIndent (1440 twips by default) from the start of the first; m:alnAt has no effect. Evidence: Windows Word PDFs of a wide equation at 12pt in 42 paragraphs and cells: m:alnAt absent, 1 and 2 give the same lines; m:wrapIndent 1440 and 0 move them by 72pt; in a 150pt cell, where a term has no room beside the indent, all lines start at one edge. In a line of text m:brk does nothing. Library scope: an equation without m:brk is not broken, and a line that is still too wide is not broken again; for m:jc center and right the lines stay one block, where Word places the first line by itself.',
});

export const WORD_EQUATION_LINE_GROUP = defineCompatibilityRule({
  id: 'word-equation-line-group',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'math-word-tabs',
    application: 'Microsoft Word',
    version: '16',
    platform: 'Windows',
  },
  description: 'A w:br in an equation starts a new line of its paragraph. The lines take the line spacing of the paragraph and break over pages like its other lines. With m:jc centerGroup (ECMA-376 §22.1.2.88) the widest line is centred and the others start at its left edge; with center and right each line is placed by itself. Evidence: Windows Word PDFs of 2 to 60 lines in Cambria Math at 11pt: a pitch of 12.84pt at single and 19.44pt at 1.5 lines, a group of 60 lines continues on the next page, and a w:br in an equation within text ends that text line.',
});

export const WORD_EQUATION_NO_FIRST_LINE_INDENT = defineCompatibilityRule({
  id: 'word-equation-no-first-line-indent',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'math-indent-word',
    application: 'Microsoft Word',
    version: '16',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.12 indents the first line of a paragraph by w:firstLine or w:hanging. Word places a line of display equations between the left and right indents and applies neither, for every m:jc. Evidence: Windows Word PDF with a first line of 72pt and a hanging indent of 36pt, in the body and in a cell, for m:jc absent, left, center and right, with a second line after a w:br, with text after one, and in a right-aligned paragraph. Library scope: a numbered paragraph keeps the offset of its body, and an equation too wide for the space between the indents, which no PDF shows, keeps the indent of its line.',
});

export const WORD_GLUE_CHARACTER_NO_BREAK = defineCompatibilityRule({
  id: 'word-glue-character-no-break',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'glue-character-line-break-sweep',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'UAX #14 classes U+00A0, U+202F, U+2007 and U+2011 as GL and U+2060 and U+FEFF as WJ: no break on either side, except that LB12a allows one after a space before GL. Word never breaks beside any of the six, and keeps an ordinary space beside one from breaking too. Evidence: Windows Word 16.0.20625 PDF exports (Calibri 11pt, 200pt text width, the token moved across the line end in 13 two-point steps): 10\u00a0kg, 10\u202fkg, abcdef\u00a0ghijkl and abcd + each of the six + efgh move to the next line whole, both inside one run and with the character in a run of its own or at either edge of a differently formatted run; abcd \u00a0efgh and abcd\u00a0 efgh also move whole (no break at their U+0020); a chain of eight seven-letter words joined by U+00A0 or U+2060 wider than the line starts a new line and is then broken at a letter, not at a joiner. Library policy, unmeasured: a glue character beside CJK text keeps the CJK character next to it on its line (the CJK text back to its last break moves down with the glued unit); kinsoku retraction never ends a line beside a glue character; a glued unit wider than its line breaks at its last grapheme boundary that is not beside a glue character (the controls never filled a line exactly at a joiner), and only a unit leading its line with no such boundary that fits breaks beside one rather than overflowing, ending the line after a U+0020 run beside the glue (it hangs) when the text before the run fits.',
});

export const FORMATTING_SEAM_NO_BREAK = defineCompatibilityRule({
  id: 'formatting-seam-no-break',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/seam-break-parity-differential.test.ts#lays %s out the same however it is cut into runs',
  },
  description: 'ECMA-376 §17.3.2 runs carry formatting, and UAX #14 finds line-break opportunities in text: a boundary between two runs is no opportunity of its own. Library policy: adjacent text runs that differ only in paint (the allow-list of text-sequence.ts paintKey) are one text for shaping, measuring, breaking, tabs, justification, reordering and intrinsic sizing, as one run is. The retained piece keeps that geometry and is never shaped in parts: paint draws each of its operations once for every paint it holds, clipped to the stretches of that paint (TextPlacement.paintSpans). A run that begins with U+0020 (WORD_SOURCE_RUN_SPACE_SEQUENCE), a seam where any other property differs, and a seam whose paints cannot be drawn apart in one shaped text (text-sequence.ts condensed, paintsStayApart: text set tighter than its glyphs by negative character spacing or a character grid of negative pitch, text of a cursive script, whose glyphs do not stand where their clusters do, or a mark, joiner, jamo or regional indicator at the seam or at the start of the text on either side of it, which may share a grapheme cluster with its neighbour) stay segment boundaries.',
});

export const WORD_KINSOKU_TABLES = defineCompatibilityRule({
  id: 'word-kinsoku-tables',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'kinsoku-table-sweep',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.16 applies the application default sets of characters that may not begin or end a line for the text language, and §17.15.1.58/.59 replace them per w:lang. Word keeps one table per East Asian language (core WORD_KINSOKU_TABLES) and selects it by the document default East Asian language (docDefaults rPrDefault w:lang@w:eastAsia); a document without one, or with any other language (en-US measured), uses the Japanese table. Every table applies between two characters and across U+0020 spaces; text of a Korean run has no break between two characters (WORD_KOREAN_WORD_BREAKS) unless w:wordWrap is off, where its table applies like the others. Across one or more U+0020 spaces (also when a no-break space joins them) a line does not break when the character after the spaces may not begin a line: the word before the spaces moves to the next line with the mark (aaaaaa )x, aaaaaa .5, aaaaaa %, aaaaaa ¢5, aaaaaa 。); when the character before the spaces may not end a line, the mark moves down with the word after the spaces (( bbbbbb). Members of neither table break at the space as usual (aaaaaa /x, aaaaaa #1, aaaaaa …, aaaaaa ー). A paragraph with w:kinsoku off breaks every mark at the space. A custom table applies only when its w:lang is the selected language and then replaces that direction of the table entirely (a ja-JP start table holding only 」 lets ), ., %, ¢ begin a line after a space); a table for another language (en-US) changes nothing. Evidence: Windows Word 16.0.20625 PDF exports of self-authored one-parameter controls: Latin sweeps put aaaaaa + space + each candidate mark + x after lead words at a 200pt line end; Japanese sweeps put each candidate mark between kana in MS Mincho, for docDefaults eastAsia ja-JP, zh-CN, zh-TW, ko-KR, en-US and absent, and 100 marks at both line ends in ko-KR paragraphs with w:wordWrap off. A mark at the line end under these tables hangs as WORD_JUSTIFICATION_PUNCTUATION_HANG decides: in compatibility mode 14 exactly one final mark of the hanging set hangs by its full advance whatever directly precedes it (。 after kana or after ╴, 】 after ﹒」, whose unit stays inside the band), a character outside the set never hangs (％ under ja-JP, ╴ under zh-TW), and mode 15 hangs none (the mark moves down with what it cannot be split from); fill sweeps stepping the text width by 0.5pt with docDefaults eastAsia ja-JP, ko-KR and zh-TW, with and without a docGrid. Library policy, unmeasured: a paragraph in which a line laid out under these tables runs its ink past the band by more than one final mark that the hanging policy of the paragraph lets hang (none where that policy hangs no mark: compatibility mode 15, table cells), or ends inside a run of Latin letters or digits that the next line goes on with, or ends at a boundary these tables forbid (between two characters by the per-character table, after U+0020 spaces by the across-space table; no legal boundary was left, or an emergency split of a unit wider than its line read widths alone), is laid out again whole (a continuation fragment from its start) with the established rules the same settings resolve to: the JIS X 4051 table (DEFAULT_KINSOKU_RULES, the only table before these) or the concatenated custom strings whatever their w:lang, with no rule across spaces, and the established seam glue; the tables then decide every other paragraph alone. A character in a run of its own follows the per-character table exactly as inside one run (the controls set each mark inside one run): when it does not fit, the character before it moves down with it (漢 x 20 + ﹐ under zh-TW breaks before the last 漢; a mark of a Latin word or a number moves down only from an earlier break opportunity, and the word is cut before it where there is none, WORD_OVERLONG_TOKEN_EMERGENCY_BREAK); a retraction never ends the line at a protected edge (a glue character, an authored noBreakHyphen) but looks past it to the last break opportunity before the glued group, cutting a word inside the group only where none is left (as an overlong word is cut), and the head a mark keeps on its line takes the glued graphemes after it; where the tables leave no legal point (nothing on the line can move, or a tab or the line start stops the search) a leader they forbid stays on the line (xxxxxxxxxxxxxxx, tab, % keeps % after the tab) and any other begins the next line; at a break after U+0020 spaces only the across-space table decides, so a paragraph with kinsoku off breaks there for every mark; the language of individual runs (the document default selects the table; one control differs: in ja-JP runs of a ko-KR document Word begins no line with 、 or 。, which the Korean table allows here); the mark and its word move only when they fit a whole line together with the unit after them, never by splitting a word, and otherwise the paragraph takes the established rules, which break at the space; intrinsic (AutoFit) minimum widths use the established rules throughout (seam glue only the tables add could only widen a minimum), and a line keeps breaking at every space in a paragraph a float exclusion reaches (the moved word would go on in a narrowed gap or a later narrower line the whole-line fit does not describe); with kinsoku off such a run member breaks before the character in the same way.',
});

/** {@link WORD_KINSOKU_TABLES}: the document's kinsoku rules, and whether a
 * custom table replaced a default set. */
export function wordDocumentKinsoku(
  settings: Pick<DocSettings,
    'eastAsiaLanguage' | 'kinsoku' | 'kinsokuCustomTables' | 'noLineBreaksBefore' | 'noLineBreaksAfter'> | undefined,
): { readonly kinsoku: KinsokuRules; readonly hasCustomKinsokuRules?: true } {
  // The per-language tables. A settings object without them (built before
  // they existed) keeps its concatenated strings as the tables of the
  // document's language.
  const language = wordKinsokuLanguage(settings?.eastAsiaLanguage);
  const asTables = (val: string | undefined) => val === undefined ? undefined : [{ lang: language, val }];
  const tables = settings?.kinsokuCustomTables ?? {
    noLineBreaksBefore: asTables(settings?.noLineBreaksBefore),
    noLineBreaksAfter: asTables(settings?.noLineBreaksAfter),
  };
  const kinsoku = resolveWordKinsokuRules({
    eastAsiaLanguage: settings?.eastAsiaLanguage,
    kinsoku: settings?.kinsoku,
    noLineBreaksBefore: tables.noLineBreaksBefore,
    noLineBreaksAfter: tables.noLineBreaksAfter,
  });
  // The default resolutions are shared objects: any other result carries a
  // custom table of the selected language.
  const defaults = resolveWordKinsokuRules({ eastAsiaLanguage: settings?.eastAsiaLanguage, kinsoku: settings?.kinsoku });
  return kinsoku === defaults ? { kinsoku } : { kinsoku, hasCustomKinsokuRules: true };
}

/** The established kinsoku resolution of a document's settings: the
 * application default table, or the concatenated §17.15.1.58/.59 strings
 * whatever their `w:lang` (WORD_KINSOKU_TABLES library policy). */
export function establishedDocumentKinsoku(
  settings: Pick<DocSettings, 'kinsoku' | 'noLineBreaksBefore' | 'noLineBreaksAfter'> | undefined,
): { readonly kinsoku: KinsokuRules; readonly hasCustomKinsokuRules?: true } {
  return {
    kinsoku: resolveKinsokuRules(settings),
    ...(settings?.noLineBreaksBefore !== undefined || settings?.noLineBreaksAfter !== undefined
      ? { hasCustomKinsokuRules: true as const } : {}),
  };
}

export const WORD_SECTION_NOTE_NUMBERING = defineCompatibilityRule({
  id: 'word-section-note-numbering',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'section-note-numbering',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.11.4/§17.11.12 make settings.xml footnotePr/endnotePr the document-wide note properties that a section without its own §17.11.5/§17.11.11 properties uses. Word numbers notes from the section properties alone: a document-wide numFmt, numStart or numRestart in settings.xml changes no note number, and a section without its own properties takes the defaults (decimal footnotes, lowerRoman endnotes, start 1, continuous). Evidence: Windows Word 16.0.20625 PDF exports with settings.xml footnotePr upperLetter + numStart 0 + numRestart eachPage (footnotes numbered 1-6 continuously), settings.xml numRestart eachPage alone (1-6), settings.xml endnotePr numFmt bullet (i, ii, iii), while the same numRestart eachPage on the sectPr restarts footnotes on every page. The view without tracked-change markup numbers from its own sections (§17.13.5.15: a deleted section mark joins its content to the next section): the notes of a section whose break is deleted take the format, start and restart of the section they join, while the view with markup keeps both. A note whose reference is deleted keeps its place in the count in both views: the first reference after a deleted one is 2. Evidence: Windows Word PDF exports of an upperRoman eachPage section and a decimal continuous one, the break between them deleted (1 | 2, 3, 4 | 5, 6 without markup; I | I, II | 4 | 5, 6 with it, as without a deletion), and of the two the other way round (I | I, II, III | I, II without markup; 1 | 2, 3 | I | I, II with it).',
});

export const WORD_EACH_PAGE_NOTE_NUMBERING = defineCompatibilityRule({
  id: 'word-each-page-note-numbering',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'each-page-note-numbering',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.11.19 restarts eachPage numbering at numStart on every page without saying how pages shared by sections, numStart and continuous neighbours combine. Word numbers a footnote of an eachPage section by its place among the eachPage footnotes on its page (1, 2, …) in the section format: numStart is not used (numStart 0 with upperLetter gives A, B; numStart 5 gives 1, 2), and two eachPage sections sharing a page count on across the section break (1, 2, 3). A running count advances for every automatic footnote and numbers the footnotes of continuous sections, so a continuous section after an eachPage one goes on with the count of all earlier footnotes (1, 2 | 1, 4, 5 | 6), and an eachPage section after a continuous one on a shared page starts at 1 (1, 2 | 3, 1, 2 | 1). eachSect restarts the count at its section start. Continued notes and custom marks take no place. Evidence: Windows Word 16.0.20625 PDF exports, 10 controls (two references per page over three pages, numStart 0 with upperLetter, a note continued onto the next page, references moved to the next page by their notes, a custom mark, eachPage/eachPage, eachPage/continuous, continuous/eachPage and numStart 5/1 sections sharing a page, eachSect sharing a page).',
});

export const WORD_VML_HORIZONTAL_RULE_PERCENT = defineCompatibilityRule({
  id: 'word-vml-horizontal-rule-percent',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.1790',
  },
  description: 'ECMA-376 Part 4 §19.1.2 does not say how to read o:hrpct on a horizontal rule (o:hr). Office reads it as tenths of a percent of the page width without margins, in the range 0 to 1000, with 1000 when it is omitted, and an explicit 0 means the length is not a percentage, so the shape\'s own width applies ([MS-OI29500] §2.1.1790 notes ss, tt, uu and fff). How the paragraph indents and a table cell change that reference is WORD_VML_HORIZONTAL_RULE_LINE.',
});

export const WORD_VML_HORIZONTAL_RULE_LINE = defineCompatibilityRule({
  id: 'word-vml-horizontal-rule-line',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2579-horizontal-rule-controls',
    application: 'Microsoft Word for Microsoft 365',
    version: '16.0',
    platform: 'Windows',
  },
  description: 'A VML horizontal rule (Part 4 §19.1.2 o:hr) on an inline pict shape stands on a line of its own: text before and after it in the same paragraph moves to separate lines. Its percentage length (WORD_VML_HORIZONTAL_RULE_PERCENT) is taken of the page width without margins less the paragraph\'s left and right indents, also inside a table cell, which a longer rule overflows: it is painted outside the cell content clip. o:hralign (ST_HrAlign §19.2.3.16, default left) places the rule in a box as wide as the paragraph between its indents that starts where its line starts: the first-line indent moves the box and does not narrow it, and w:jc does not move the rule. Evidence: Windows PDF export of synthetic controls on A4 with 72pt margins (451.3pt text width): a 50% centred rule between two words gives three lines and x=184.8, w=225.6; firstLine 36pt, 50% right gives x=333.7, w=225.6 (36pt past the margin); left 72pt hanging 36pt, 50% right gives x=297.7, w=189.6; text, a 50% centred rule and text under that hanging indent give three lines with the rule centred in 144..523.3pt; left and right 72pt with 100% give x=144, w=307.3; jc=left with hralign=center is centred and jc=right with hralign=left starts at 72pt; in a 200pt cell 100% is 451.3pt from the cell start and 25% right is 112.8pt ending at the cell edge; in a 100pt cell 50% is 225.6pt. The height of its line is WORD_VML_HORIZONTAL_RULE_LINE_BOX.',
});

export const WORD_VML_HORIZONTAL_RULE_LINE_BOX = defineCompatibilityRule({
  id: 'word-vml-horizontal-rule-line-box',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-179-table-line-and-box-rules',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'No specification gives the line of a VML horizontal rule (Part 4 §19.1.2 o:hr). In Windows Word the rule is an inline object 2.5pt higher above and below than the rule, without a descent; 2.5pt is a measured constant of Word, the same for rules of 0.75, 1.5, 3 and 6pt and run fonts of 6, 10 and 20pt. Controls (mode 15, paragraphs of the rule alone, seven line spacings): an automatic line is at least the multiple of the single line of the font of the run that holds the rule, whatever the paragraph mark, with the object at the bottom of the single line and the rest below it; an atLeast line does not count the font and has the object at its bottom; an exact line has the bottom of the object on the baseline that an exact line gives an inline object. Beside text of its paragraph the line of the rule is the object alone (8.2pt for a 3pt rule, #2579 controls).',
});
/** {@link WORD_VML_HORIZONTAL_RULE_LINE_BOX}: the room above and below a rule, pt. */
export const WORD_VML_HORIZONTAL_RULE_GAP_PT = 2.5;

export const WORD_NOTE_NUMBER_FORMAT_DEFAULTS = defineCompatibilityRule({
  id: 'word-note-number-format-defaults',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §§2.1.306, 2.1.307, 2.1.308',
  },
  description: 'ECMA-376 §17.11.17 makes decimal the default endnote numbering format when endnotePr/numFmt is omitted; Word uses lowerRoman instead ([MS-OI29500] §2.1.306(a)). ECMA-376 §§17.11.17/17.11.18 allow numFmt="bullet" for endnotes and footnotes; Word numbers such notes with decimal instead ([MS-OI29500] §§2.1.306(b), 2.1.307(b)). ECMA-376 §17.11.20 types numStart as an integer; Word defines it as an unsignedShort ([MS-OI29500] §2.1.308), so a value outside 0-65535 is not a Word start and the default 1 applies. The footnote default stays decimal. Windows Word 16.0.20625 exports of endnote controls without endnotePr print the first endnote reference as "i".',
});

/** Whether a §17.11.20 numStart is a Word start value (an unsignedShort,
 * WORD_NOTE_NUMBER_FORMAT_DEFAULTS). */
export function wordNoteNumberStartIsValid(start: number): boolean {
  return Number.isInteger(start) && start >= 0 && start <= 0xffff;
}

/** Effective §17.11.17/.18 note numbering format under
 * WORD_NOTE_NUMBER_FORMAT_DEFAULTS: an absent endnote format is lowerRoman,
 * an absent footnote format decimal, and bullet numbers as decimal. */
export function wordNoteNumberFormat(
  kind: 'footnote' | 'endnote',
  format: string | undefined,
): string {
  if (typeof format !== 'string' || format.length === 0) {
    return kind === 'endnote' ? 'lowerRoman' : 'decimal';
  }
  return format === 'bullet' ? 'decimal' : format;
}

export const WORD_TAB_DISPLACED_READING_FRAME = defineCompatibilityRule({
  id: 'word-float-tab-reading-frame',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898',
    application: 'Microsoft Word',
    version: '16.0.20527.20088',
    platform: 'Windows',
  },
  description: 'Stop eligibility stays margin-relative (ECMA-376 §17.3.1.37). With the compatibility mode absent or below 15, an authored stop moves with a float-displaced leading line edge, and a cell whose displaced target lies outside the float window is placed there anyway: it overlaps the float or runs past the margin (and off the page) instead of breaking the line. From mode 15 stops are not displaced; an end/center/decimal cell is limited to the window by WORD_ALIGNED_TAB_CELL_FIT_BACK and a left/start stop past the window breaks the line. Evidence: issue #1672 controls (mode absent; ordinary left/right/center/decimal tabs, one/two tabs, both directions, either float edge, no-float counterexamples; PR #1698, Windows re-export for #1896), and the blk-0898-tabs-float controls of #2047 (Windows Word 16.0.20527, modes absent, 14 and 15; Courier New 12; a 150 x 10 pt square-wrapped float at either column edge narrowing line 1; right stops at 200, 300, 360, 400 and 481.9 pt, center, decimal and left stops at 360/400 pt, a single word and a six-word cell, LTR rows and bidi end/start rows; jc left, both, distribute, lowKashida). Modes absent and 14 are identical: every cell sits at stop + displacement (for example right 360 pt beside a left float ends at 510 pt, past the 481.9 pt margin; right 481.9 pt ends off the page), or over the float when the float is on the trailing side. Mode 15 places every row at its undisplaced stop or limited to the window end. Two pre-15 rows (jc left six-word cell, jc distribute bidi start stop) were instead set below the float with undisplaced stops; their siblings with identical geometry under other justifications were not, and this unexplained exception is not emulated. The renderer reproduces 76 of the 84 #1672 positions exactly (all single-tab and in-window cases); in the 8 two-tab cases the second tab starts past the right margin, where Word advances it 14 pt at 10 and 20 pt (tabs-floats-overflow-font20) while the library keeps the automatic grid (10 pt further), an unexplained residual. Library scope: the overflow applies only when the rest of the paragraph (every later cell to the paragraph end or line break) is no wider than the paragraph, and not in a second gap on the same baseline (WORD_FLOAT_GAP_FLOW); longer content (an empty cell before a long one included) and continuation gaps were not measured and keep the window containment.',
});

// {@link WORD_TAB_DISPLACED_READING_FRAME} displaces stops and lets
// out-of-window cells overflow in the modes of
// DocxCompatProfile.tabDisplacedReadingFrame.

/** Projection of {@link WORD_TAB_DISPLACED_READING_FRAME}. The caller has already
 * selected the next eligible stop in margin coordinates. */
export function wordFloatTabStopPosition(
  stopPosition: number,
  custom: boolean,
  leadingShift: number,
): number {
  return custom ? stopPosition + Math.max(0, leadingShift) : stopPosition;
}

export const WORD_TAB_GLUED_TO_FOLLOWING_TEXT = defineCompatibilityRule({
  id: 'word-tab-glued-to-following-text',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898',
    application: 'Microsoft Word',
    version: '16.0.20527.20088',
    platform: 'Windows',
  },
  description: 'A tab character offers a line break before itself but not after itself: it stays with the text that immediately follows it. When the first unbreakable unit after a tab does not fit behind the tab\'s stop, the line breaks before the tab, which moves to the next line and resolves its stop there; a tab that starts a line keeps its unit, which is then broken by characters in the room left behind the stop. A space after the tab is an ordinary break opportunity (the tab and space end the line). Evidence: #2051, blk-0898-tabs-move controls (Windows Word 16.0.20527, compatibility modes absent, 14 and 15 identical; Courier New 12; jc left, both, distribute, lowKashida and highKashida; LTR left stops and bidi start stops): label + tab + a 24-character word at a 324 pt stop (the tab moves and the word is broken after 21 characters, 8 under the highKashida line-fit reserve); two stops 144/324 pt with a 180 pt label (the word lands whole at 144 pt on line 2); a space before the tab (same); a space after the tab (the word starts line 2 at the margin); a leading tab (the word is broken after the stop on line 1); an automatic 36 pt stop (the word lands at 36 pt); an 80-character word (moved, then broken behind the stop on line 2); a 20-character word that fits (stays). Before, the tab ended line 1 and the word started line 2 at the margin. Library scope (wordTabGlueUnit in line-breaker/tabs.ts): every measured word was one plain run; a tab followed by a word that continues across a formatting seam, holds an optional hyphen, a hyphen/URL or SEA/CJK opportunity, a no-break hyphen, fitText, ruby or tate-chu-yoko, or that lies on a snapToChars grid, a word in a run against the paragraph direction (a left-to-right run in a bidi paragraph: the #1672 r4 controls end such a line with its tabs), and a positional tab, keep the earlier behaviour (the tab may end the line). Beside a float, mode 15: a tab to a left or automatic stop and the first unit of the text after it take a gap together or not at all. If the gap cannot hold both, a line with content before the tab ends there, and a line that starts with the tab goes to the next gap or line that holds both, each gap giving the tab its own stop. Only on a line no float narrows is the unit broken behind the stop. Evidence: Windows Word PDFs of 21 paragraphs in mode 15 (Courier New 12, a 468pt column, gaps of 32 and 60pt at either end and at both ends of a square-wrapped shape; one and two tabs, after a word too; automatic stops, left stops at 100, 430 and 450pt and a right stop at 460pt; words of 2 to 7 characters, ideographs, a tab alone; jc left and both): the rule gives the lines of all. Known to differ: the same 21 paragraphs in mode 14, where Word moves automatic stops with the gap too and breaks the word behind the stop inside the gap, or lets the paragraph run on past the margin; a float-narrowed line of a mode before 15 and a right-to-left paragraph keep the earlier behaviour. The least width of an AutoFit column has a rule of its own (WORD_AUTOFIT_LEAST_WIDTH_UNITS).',
});

export const WORD_TAB_STOP_PAST_LINE_END = defineCompatibilityRule({
  id: 'word-tab-stop-past-line-end',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'tab-stop-past-line-end',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.37 measures tab stops from the text margin and does not say what a stop at or past the end of the line does. (1) Before compatibility mode 15 Word uses an authored stop there as any other, wherever the line ends (text margin, right indent, table cell), and the line then has no end: all text up to the next line break stands on it, past the cell or the page. In mode 15 Word does so only where a right indent ends the line and the stop lies inside the text margin; the line then ends at the text margin. A line that a stop took past its end is neither aligned nor justified: its text starts at the start of the line. Where the text before the tab fills the line, the tab moves to the next line first and uses its stop there. (2) Any other tab stays on its line only if its stop is not past the end of the line and, with the stop at the end, no text follows it directly (a space, a tab, a line break or the end of the paragraph may). Otherwise it moves to the next line, also from a line that holds tabs alone. If that happens to the first tab of a line, the tab takes the whole line and the text after it starts the line below. This holds for automatic stops in every mode, for authored stops at the text margin and in cells in mode 15, and for right and center stops past the end there if their cell fits the line and a further tab ends it. Otherwise the cell of such a stop ends at the end of the line (WORD_ALIGNED_TAB_CELL_FIT_BACK), and a cell at a stop exactly at the end stays there while a further tab after it leaves the line. Evidence: Windows Word PDFs of 669 paragraphs in modes 12, 14 and 15 at a text margin, at a right indent and in a fixed cell. Lines of 100pt; left, right, center and automatic stops at 95 to 200pt; one to three tabs, with text, spaces, a line break or nothing after them; words, one long text (790pt on one line in modes 12 and 14), ideographs, two runs; jc left, center, right and both; hanging indents. The rule gives the lines and places of 657 of them. The other 12 hold a stop 5pt before the end of the line and an ideograph or a word in a run of its own that does not fit behind it: Word gives such a tab a line of its own too, which WORD_TAB_GLUED_TO_FOLLOWING_TEXT leaves out. Nine more files (313 paragraphs in modes 14 and 15) hold forms of real documents on a 468pt line, in the body, a header, columns of 216pt and on a character grid: tables of contents, headers with a center and a right stop, forms, decimal stops. A square-wrapped picture inside the right indent does not hold the stop back: before mode 15 the text stands over the picture, on the same line (nine paragraphs, stops at 200 to 480pt); in mode 15 the cell of a right or center stop ends at the end of the line, clear of the picture. A line without an end is at most 22in long, the widest page: with a right stop at 280pt, a right indent of 360pt and 100 words of 25pt it ends after 1570pt, where the next word would reach 1595pt, in mode 14 and without a mode. Not covered: in mode 15 the text at a left stop beside such a picture, which Word sets below the picture; a line that a float narrows (WORD_TAB_DISPLACED_READING_FRAME) and right-to-left paragraphs (WORD_TAB_STOP_PAGE_EDGE_CLAMP). Not Word: the tabs of a source laid out as LibreOffice does (libreOfficeLineBoxes) keep the line breaker\'s own rule.',
});

export const WORD_ALIGNED_TAB_CELL_TRAILING_SPACES = defineCompatibilityRule({
  id: 'word-aligned-tab-cell-trailing-spaces',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'tab-stop-past-line-end',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The spaces at the end of the text after a right or center tab take no part in its alignment: the visible text ends at a right stop or is centered on a center stop, and the spaces stand behind it. A tab after them starts from their end. ECMA-376 §17.18.84 aligns the text without naming its spaces. Evidence: Windows Word PDFs, modes 14 and 15 at a text margin, at a right indent and in a fixed cell: one and two spaces before a further tab, before the end of the paragraph and before a tab that nothing follows; right stops at 60, 120 and 143pt and a center stop at 60pt (60 paragraphs, all places met). Not covered: decimal stops, positional tabs and right-to-left paragraphs.',
});

export const WORD_ALIGNED_TAB_CELL_FIT_BACK = defineCompatibilityRule({
  id: 'word-aligned-tab-cell-fit-back',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898',
    application: 'Microsoft Word',
    version: '16.0.20527.20088',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.37/§17.18.84 align the text after an end (right), center or decimal stop to that stop; neither says what happens when the aligned cell does not fit the line. Word fits such a cell as if the tab had no gap and then lets the gap take the line\'s leftover room, up to the stop-aligned gap, so the cell slides back toward the pen and ends at the line (or float window) end. On a justified line that still has justification opportunities the gap stays empty and the slack is justified instead. A start (left) stop never slides: its gap is fixed at the stop and the cell wraps at the line end, in left-to-right and bidi paragraphs alike. Evidence: #2050, blk-0898-tabs-rtl controls (Windows Word 16.0.20527, compatibility modes absent, 14 and 15; Courier New 12; jc left, both, distribute and lowKashida; every row in a bidi paragraph with Hebrew text and as a left-to-right twin): start stops at 72/216/360 pt, a leading tab, an automatic stop and two stops keep their gaps (line 1 holds 11/7/3/7/8/5 four-character tokens, against 12/12/12/13/9/7 when the last gap shrank); a 216 pt start cell overflowing by 0.6 pt wraps its last token; a center stop at 360 pt whose 280.8 pt cell would end at 500.4 pt ends at the 481.9 pt margin instead (start 201.1 pt), and a decimal stop at 360 pt with an overflowing cell starts its cell at 42.6 pt, ending line 1 at the margin, under jc left; under both, distribute and lowKashida that line starts its cell at the pen and is justified. End and center cells wider than the room before the stop start at the pen. #2047 blk-0898-tabs-float controls in mode 15 limit end, center and decimal cells beside a float to the window end (right/center/decimal 400 pt beside a right float end at 331.9 pt). Right- and center-aligned paragraphs with such a cell are unmeasured and treated like left-aligned ones. Because tab stops stay put, justification widens only gaps after a line\'s last tab, soft-wrapped lines included: with two start stops at 144/288 pt the first cell keeps its natural spacing under both, distribute and lowKashida (before, its gap took a share of the slack and the second cell started 4.2 pt late). Library scope: the measured bidi rows held right-to-left (w:rtl) runs after the tab, so in a bidi paragraph only such a cell keeps its start gap or defers its fitted-back gap, while a cell starting with a left-to-right run keeps the earlier provisional gap that the bidi walk shrinks; a decimal cell without a real separator (only the numeric fallback point) keeps the earlier allocation in either direction (the in-place bidi walk, the stop-aligned left-to-right gap). Every measured fitted-back cell was the last on its line, so a cell ended by a later tab keeps the earlier stop-aligned gap (left-to-right) or the bidi walk\'s in-place fit, and only a line\'s last tab takes slack. Bidi lines defer the fitted-back gap like left-to-right ones (the D2 bidi rows: zero gap under both, distribute and lowKashida, the leftover room under left). A line whose slack goes into Arabic kashida elongation counts as justified and keeps the gap empty (unmeasured: the lowKashida rows were Latin and Hebrew). Under a WORD_KASHIDA_LINE_FIT reserve a fitted-back cell is admitted against the band, as an aligned cell is in both directions (centre cells under a reserve are unmeasured there).',
});

export const WORD_POSITIONAL_TAB_AVAILABLE_BAND = defineCompatibilityRule({
  id: 'word-positional-tab-available-band',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'tabs-floats-round3',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'Issue #1672 Word exports cover all 36 positional-tab combinations of left/center/right alignment, margin/indent reference, LTR/RTL paragraph direction and no/left/right float. Word intersects the normative reference box (ECMA-376 §§17.3.3.23, 17.18.71, 17.18.73) with the available float band and aligns the following cell in reading order; no-float references remain unchanged. A target at the current pen is reachable without a line break; only a target behind it requires the next line. RTL must retain the positional descriptor through the bidi post-pass rather than resolving it as an ordinary tab. Evidence: issue #1672 controls (36 combinations, PR #1698), re-exported in Windows Word 16.0.20430 for #1896 with every in-band line identical to the earlier export.',
});

/** Reference-box projection of {@link WORD_POSITIONAL_TAB_AVAILABLE_BAND}. */
export function wordPositionalTabReferenceBox(
  referenceStart: number,
  referenceEnd: number,
  bandStart: number,
  bandEnd: number,
  narrowed: boolean,
): Readonly<{ start: number; end: number }> {
  return narrowed
    ? { start: Math.max(referenceStart, bandStart), end: Math.min(referenceEnd, bandEnd) }
    : { start: referenceStart, end: referenceEnd };
}

export const WORD_FIXED_PARAGRAPH_AUTO_SPACING_STORED_MARGINS = defineCompatibilityRule({
  id: 'word-fixed-paragraph-auto-spacing-stored-margins',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'paragraph-auto-spacing-stored-margin-matrix',
    application: 'Microsoft Word',
    version: '16.113.3',
    platform: 'macOS 27.0',
  },
  description: 'With doNotUseHTMLParagraphAutoSpacing enabled, Word for Mac retains stored paragraph before/after spacing instead of imposing Part 4 §14.8.3.15 fixed 5pt/10pt automatic margins. Eighteen fixed-setting documents and eighteen HTML-setting counterexamples cover direct and inherited automatic flags, explicit false, missing/zero/5pt/20pt stored values, line-unit conflicts, adjacent automatic paragraphs and page edges. Three faces at 8/12/24pt and a separate 6/18/36pt Normal-style-size sweep show no face- or inline-size-dependent amount. The fixed-setting projection preserves the already resolved stored numerical margins; it does not invent a second line-unit interpreter. Without that setting, WORD_HTML_PARAGRAPH_AUTO_SPACING applies. This is an approved Word compatibility choice, not the normative fixed-pair rule or a claim that other Office versions/HTML consumers share this behavior. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

export const WORD_FIXED_PARAGRAPH_SPACING_ADDITIVE_GAP = defineCompatibilityRule({
  id: 'word-fixed-paragraph-spacing-additive-gap',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'html-paragraph-auto-spacing-controls',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.33 makes the gap between two paragraphs the maximum of the first one\'s space after and the second one\'s space before, and Word folds them that way while Part 4 §14.8.3.15 doNotUseHTMLParagraphAutoSpacing is off. With the setting on, Word adds the two for every adjacent paragraph pair, automatic flags on or off. Evidence: Windows Word 16.0.20527 PDFs of 25 synthetic fixed-setting controls (Arial, exact 12pt lines, stored before/after 3/8pt, compatibility mode 15) beside their setting-off counterparts. Two adjacent automatic paragraphs step 12 + 8 + 3 = 23pt (14pt maximum without the setting) whatever the docDefaults, Normal-style, paragraph-style, paragraph-mark or inline size (8 to 36pt). An automatic paragraph before or after a stored 3/8pt one also adds (8 + 3), in body flow, between items of one numId, of numIds sharing an abstract definition and across list levels, and inside three-paragraph and mixed plain/automatic table cells; a paragraph whose stored before or after is 0 adds nothing on that side. The first body and first cell paragraph keep their stored before (WORD_FIXED_PARAGRAPH_AUTO_SPACING_STORED_MARGINS). A Windows Word 16.0.20430 retest of three-paragraph controls without automatic flags (stored 0/5/20pt on both sides) steps 13.8/23.8/53.8pt, so stored-only neighbours add too, while the same paragraphs fold to the maximum without the setting. A follow-up set of 16 controls on the same build measures the other flows and contextualSpacing with the setting on and off. Headers, footers, footnotes, VML text boxes and text frames add too (8 + 3pt between an automatic and the next automatic or stored paragraph; the first header, text-box and frame paragraph keeps its stored 3pt before). With contextualSpacing, each toggling side of a same-style pair removes its own contribution and the other side is kept whole: an earlier-only toggle leaves the later before (3pt for 8/3, 8pt for 3/8, where the maximum fold leaves 0 and 5pt), a later-only toggle leaves the earlier after, both toggles leave 0, and paragraphs of different styles add (11pt); automatic paragraphs behave the same. A paragraph with automatic flags and no stored value anywhere has 0pt on that side; stored values from its paragraph style apply (5/11pt), as do automatic flags inherited from the style.',
});

export const WORD_HTML_PARAGRAPH_AUTO_SPACING = defineCompatibilityRule({
  id: 'word-html-paragraph-auto-spacing',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'html-paragraph-auto-spacing-controls',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.33 beforeAutospacing/afterAutospacing ask for the spacing an HTML user agent would give the paragraph, and Part 4 §14.8.3.15 says the same while doNotUseHTMLParagraphAutoSpacing is off; neither, nor the [MS-OI29500] §2.1.60 note on §17.3.1.33 (which covers only line-unit inheritance), gives an amount or says where it applies. Observed Word behaviour without the fixed setting: (1) each automatic side is 14pt; (2) like an HTML margin at a box edge, it is dropped before the first block of a table cell, the document body, a header and a text box, and after the last block of a table cell; (3) like the zero margins of HTML list items, it is dropped between two adjacent paragraphs of the same list, at any level: the earlier one loses its automatic after, the later one its automatic before. A list is one abstract numbering definition (§17.9.15), so numIds sharing it continue the list. Stored (non-automatic) values, explicit 0 included, stay, and adjacent margins still fold by the §17.3.1.33 maximum and §17.3.1.9 contextualSpacing. Evidence: 61 synthetic controls (Arial, exact 12pt lines, stored before/after 3/8pt, compatibility mode 15) exported by Windows Word 16.0.20527. The amount stays 14.0pt for both-sided, before-only and after-only paragraphs and between adjacent automatic paragraphs while the docDefaults, Normal-style, paragraph-style or paragraph-mark size is 8, 11, 20 or 36pt (inline 12pt), and while the inline size is 8, 20 or 36pt. Dropped: before the first body paragraph (also after a leading vanished empty paragraph, but not after a leading table); before the first and after the last paragraph of a cell (single, three-paragraph, plain+automatic and automatic+plain cells; a paragraph after or before a nested table keeps that side); before the first paragraph of a header and of a text box; between items of one numId, across levels 0/1, of numIds sharing an abstract definition, of style-defined numbering, next to a stored, after-only, before-only or plain item, and across a vanished unnumbered paragraph. Kept: next to an unnumbered paragraph or another abstract definition, across a vanished numbered paragraph to an unnumbered one, after the last paragraph of a footer and of the body, and before the first paragraph after a continuous section break. contextualSpacing between same-style automatic paragraphs leaves no gap. With the fixed setting every control keeps the stored 3/8pt values on every edge and list item (WORD_FIXED_PARAGRAPH_AUTO_SPACING_STORED_MARGINS), and adjacent sides add instead of folding (WORD_FIXED_PARAGRAPH_SPACING_ADDITIVE_GAP). Public-corpus Word PDFs agree (14.0pt gaps at 10.5/12/18pt text; a 40-row table of one-paragraph cells fits one page). Library scope: footer and note starts, note and text-box ends and the first paragraph of a nextPage section were not measured and keep their automatic sides; page-top suppression after a page break belongs to the pagination rules. In body flow, and in table cells except for the last paragraph of the cell (WORD_HIDDEN_CELL_PARAGRAPH_JOINS_NEXT), a swallowed vanished paragraph is no neighbour. A follow-up set of 16 controls on the same build agrees: 14pt gaps between automatic paragraphs of a header, footer, footnote, VML text box and text frame; the first paragraph of a text frame keeps its automatic before; automatic flags inherited from a paragraph style apply; and contextualSpacing folds automatic sides like stored ones.',
});

export const LIBRARY_ABSENT_FACE_FALLBACK_LINE_BOX = defineCompatibilityRule({
  id: 'library-absent-face-fallback-line-box',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/native-route-line-metrics.test.ts#sizes every native route in the painting family\'s Office class',
  },
  description: 'Library policy (user decisions 2026-10-16 and 2026-12-06): a native CSS family list paints with its first available face, the authored face when the viewing host has it installed and a browser fallback otherwise, and the span is sized from that painting face, never from a table of named faces. Word lays out with the authored face it has, so pagination differences from Office caused by a missing or different font are accepted. Registered faces (embedded, served, application) use their own geometry. The painting face\'s normal line (Canvas font box plus the CSS normal-line leading, measured per exact list and tuple in the document realm before layout and re-verified by the laying-out realm) sizes the clusters that face is proven to draw (native-route-line-metrics.ts). A CSS normal line shows no OS/2 code pages, so the Office line class is the measured family\'s record in the document (§17.8.3.20 w:sig@csb0 bits 17-20, else the §17.8.3.2 charset; core far-east-class.ts): a measured native family with a Far East record takes 1.3 x its measured box with the added leading split evenly. An authored family without a record that itself paints takes its installed face\'s class (WORD_UNRECORDED_FACE_LINE_CLASS). A native fallback without a record keeps its own normal line (line-breaker/font-metrics.ts measuredMetricForAuthoredClass), unless it stands in for an absent Far East face (LIBRARY_ABSENT_FAR_EAST_FACE_LINE). A generic keyword that is the first available family (every named family before it is absent) is measured the same way, in no content language, the state in which layout measures its text. Spans drawn by a later fallback alone (a span drawn in part: WORD_MISSING_GLYPH_LINE) and unidentified faces keep the Canvas box. No viewer-OS or font-name branch is involved. Library policy, no Office measurement: a deliberate project decision to lay out with the face that actually paints; explicitly not an Office rule.',
});

export const LIBRARY_ABSENT_FAR_EAST_FACE_LINE = defineCompatibilityRule({
  id: 'library-absent-far-east-face-line',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/native-route-line-metrics.test.ts#gives an absent Far East face one line height, whichever face paints',
  },
  description: 'Library policy: the single line of an authored face that the viewing host lacks and that the document records as Far East (§17.8.3.20 w:sig@csb0 bits 17-20, else the §17.8.3.2 charset), and of East Asian text in any other face the host lacks, is 1.3 em, placed on the box of the face that paints with the same room above and below. Nothing in the document gives the line height of such a face: the font table (§17.8.3) names it and records its code pages, charset, family, pitch and panose, no vertical metric. Word gives every Far East face 1.3 x its usWin box (WORD_UNRECORDED_FACE_LINE_CLASS), and the box of a face drawn on the ideographic em square is at least 1 em, as for MS Mincho and MS Gothic (1.30 em lines); Yu Mincho, Yu Gothic (1.67) and Meiryo (1.94) have more. WORD_EAST_ASIAN_GRID_LINE_ALLOCATION already counts grid cells from 1.3 em where no face data exists. The leading of the painting face says nothing about the absent one, and it decides whole cells: Noto Sans JP (1.45 em) and the serif keyword of a Japanese macOS (1.50) need two cells of a grid of 1.3 to 1.5 em, where MS Mincho takes one; one cell too many adds pages, a line somewhat too low does not. 1.3 x the box of the painting face would be 1.88 em for Noto Sans JP and double an 18 pt grid at 10.5 pt. The result does not depend on which characters of a span the painting face draws. Measured against Word PDFs of 149 documents with East Asian text, with the Microsoft, Yu and Noto faces of the host present or hidden: closer than the line of the painting face in each case. A substitute that a font source declares for the absent face (FontSubstitution) gives the same line; a font that is to keep its own is served under the authored name. Not covered: a face a font source serves only as a fallback of the family list, whose line is its Canvas box and whose grid cells are counted from 1.3 em by WORD_EAST_ASIAN_GRID_LINE_ALLOCATION, lines of another producer (plain and LibreOffice boxes), which keep the box of the painting face, and a served file without OS/2 code pages, for which the library has no line metric.',
});

export const WORD_UNRECORDED_FACE_LINE_CLASS = defineCompatibilityRule({
  id: 'word-unrecorded-face-line-class',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'font-record-class',
    application: 'Microsoft Word',
    version: '16 (Microsoft 365, export build unrecorded, 2026-12-23)',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.8.3 describes the font table as information for finding and substituting a font and gives it no part in line height. Word sizes a line from the face it draws, whatever the font table says: 1.3 x usWinAscent + usWinDescent for a face with an OS/2 Far East code page (ulCodePageRange1 bits 17-20), else the hhea ascender, descender and line gap; the largest face of a line counts, and a line grid rounds it up to whole cells. Evidence: 36 synthetic documents, 13392 paragraph pairs at 10.5, 11 and 14 pt in compatibility modes 14 and 15, without a line grid and on 14 and 18 pt grids, with the face named for East Asian text, for Latin text, for both, by a style and through the theme. Each set was written with the full font record, charset only, a record without charset, no record, no font table part, and a record of the opposite class; the line height differs between them by at most 0.2 pt (PDF rounding). MS Mincho, Yu Mincho, Meiryo, Malgun Gothic and SimSun stay at 1.3 x their usWin sum and Arial at its hhea line in all six. SimSun-ExtB, which has the code-page bit and neither kana nor Han, takes 1.3 as well, so Word reads the code pages, not the glyphs. The record only selects the substitute of a missing face. Application here: a record that states a class is used as is (producers write it from the face; in the documents examined it disagreed with the face in five of about 3300, all with an all-Latin record); a record that states none, also the ANSI charset beside a zero w:csb0 that is written for a font the producer lacks, leaves the class to the installed face, and so does an alternate name (w:altName) that finds an installed face, because the parsers hand it the record of the font that names it. No web API shows its code pages, so the class is Far East when the authored family itself draws kana, Han or Hangul (core nativeFamilyDrawsFarEast; 450 of 458 families installed on macOS agree with their code pages). A fallback that paints for a missing authored family does not lend it a class. Not covered: faces a page registers without readable tables, useFELayout, and the missing-face substitutes.',
});

/** ECMA-376 §17.3.1.33 sizes a line by its tallest character and does not say
 * how a character missing from the run's font takes part. */
export const WORD_MISSING_GLYPH_LINE = defineCompatibilityRule({
  id: 'word-missing-glyph-line',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'missing-glyph-line',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'A character that the font of its run lacks changes only the line it stands on: Word draws it with another face, whose line counts there, and every other line of the run keeps the line of the run\'s own face. Windows Word controls, 11 pt MS Mincho paragraphs of kana in one run with one mark each, 187 marks in four document languages: the lines without the mark stay 14.3 pt apart (1.3 x the MS Mincho box) whether MS Mincho has the mark or not, and a line with a mark drawn from Yu Gothic is 16.1 to 16.6 pt high. Application here: a measured face lends its line to every span it draws in part, since a span is often a whole paragraph; the face that draws the missing character is not measured, so its extra height is left out. Not covered: a face outside the Far East class in a span with East Asian text it lacks keeps the East Asian fallback line, and a span the face draws nothing of keeps the Canvas box.',
});

/** ECMA-376 §17.3.1.33 sizes a line by its text and does not say whether a
 * space takes part. */
export const WORD_SPACE_LINE_HEIGHT = defineCompatibilityRule({
  id: 'word-space-line-height',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898-u3000',
    application: 'Microsoft Word',
    version: '16.0.20527.20088',
    platform: 'Windows',
  },
  description: 'A run of spaces (U+0020, U+2002, U+3000) adds nothing to the height of a line, whatever its size, its face, its w:position and its place in the line; a no-break space counts as a letter. A line that holds nothing else has the height of the character that ends it, the paragraph mark or a manual break. Windows Word controls of 10pt Arial, modes 14 and 15 with equal results, off the grid and on an 18pt lines grid: spaces of 16pt, in Segoe UI Symbol or MS Mincho, at the start, in the middle and at the end of a line and at the end of the paragraph leave lines of 11.5pt, where a no-break space of 16pt takes 17.2pt; beside text raised or lowered by 6pt an unmoved space or tab adds nothing, at 1.15 spacing too, where a letter makes the line 2.1 to 6pt higher. Paragraphs of a 16pt space alone, alone with an 8pt space or a tab, or raised by 6pt take the 11.5pt of their 10pt mark, those of an 8pt space the 18.4pt of a 16pt mark, and a 16pt space before a 10pt break takes 11.5pt. In a vertical section the same spaces add nothing across the line, and text raised between unmoved spaces stays on the axis as if all of it were raised. 12pt Times New Roman words with U+3000 in MS Mincho between them stay 13.8pt apart, where a line of MS Mincho text is 15.6pt (blk-0898-u3000 and justify-1934 sets; compatibility modes unset, 11, 12, 14 and 15 agree). The same documents without compatibilityMode, with 11 and 12, and two of them saved as DOC put every line in the same place. Beside a 5pt inline picture, before or after it, with text on the line or without, a 16pt space adds nothing either (9 orders in each mode); only a space before a picture with no text makes 18.4pt before mode 15, which is not reproduced. Library scope: a line of spaces that a wrap ends keeps the line of the space, which was not measured. LibreOffice line boxes keep the portion\'s own box (LIBREOFFICE_FONT_LINE_BOX).',
});

/** ECMA-376 Part 4 §14.8.3.29 `w:noLeading` leaves out "the additional
 * leading" of a line and does not say where it comes from. */
export const WORD_NO_LEADING_LINE = defineCompatibilityRule({
  id: 'word-no-leading-line',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'no-leading',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The leading that w:noLeading leaves out is the hhea line gap of the face: its line is the hhea ascender plus descender, in every line rule, in table cells and on a line grid. Windows Word controls, 10.5 pt, single, 1.5 and at-least spacing: Times New Roman lines go from 12.05 to 11.65 pt and Arial from 12.08 to 11.76 (18.1 to 17.45 and 17.6 at 1.5), while Cambria, whose gap is 0, and the Far East faces MS Mincho, Yu Mincho and Meiryo (1.3 x usWin) keep their lines, as does a line that mixes them. On an 18 pt grid the cells stay and the baseline of a Times New Roman line, centred in its cell, rises by half the gap. Modes 11, 12 and 14, a document without the mode setting, and a Word 97-2003 file saved from the mode 11 control are equal; mode 15 ignores the element.',
});

export const LIBREOFFICE_FONT_LINE_BOX = defineCompatibilityRule({
  id: 'libreoffice-font-line-box',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'odt-font-line-box',
    application: 'LibreOffice',
    version: '26.8.2.2',
    platform: 'macOS (headless PDF export)',
  },
  description: 'Producer line boxes of a model source laid out as LibreOffice lays lines out (DocumentSettings.__libreOfficeLineBoxes; DOCX never sets it, and ODF does not define line metrics). A line not snapped to a line grid takes each face\'s own normal line: the hhea ascender above the baseline and the hhea descender plus the whole hhea line gap below it, with OS/2 sTypo values when fsSelection USE_TYPO_METRICS is set and usWin values without a gap when hhea is empty (vcl FontMetricData::ImplCalcLineSpacing). The line\'s ascent and descent are the largest of its runs\', so the text is pinned to the line top and a proportional multiple scales that whole box, adding its extra space below. No Far East 1.3 x usWin box applies. Evidence: odt-font-line-box controls, 12 pt text on a 200 x 200 pt page with 20 pt margins, paragraphs "One", "Two", a 6 pt + 24 pt line, "あいう" and "Five": Hiragino Sans W4 (hhea 880/-120/500) baselines 30.55, 48.55 (pitch 18.00 = 1.5 em, where Word\'s Far East box gives 19.61), mixed-line baseline 77.10 (24 pt ascent above the 12 pt line\'s 0.62 em below); Hiragino Mincho ProN and Hiragino Sans GB identical; Meiryo (hhea 2171/-901/0, Word 1.95 em) baseline 32.70 and pitch 18.00; MS Mincho (220/-36/0 per 256, Word 1.3 em) baseline 30.30 and pitch 12.00, also unsnapped on a page with a line grid; Liberation Serif and Times New Roman baseline 30.70, pitch 13.80 (the 0.51 pt gap below the text, where Word puts it above); Arial baseline 30.85, pitch 13.80. At 200% the Hiragino Sans baseline stays 10.55 pt below the line top and the pitch is 36 pt; at least 30 pt puts the baseline the descent plus line gap (7.45 pt) above the line bottom. Grid-snapped lines keep the plain projection of the grid rule, and vertical text keeps Word\'s projection (only horizontal lines were measured). Two settings.xml items change the box (LibreOffice reads them only from a configuration set whose ooo prefix is declared, and an item missing from a present set as false): AddExternalLeading false drops the line gap (DocumentSettings.__libreOfficeNoExternalLeading; 12 pt Hiragino Sans 12.00 pt, Liberation Serif 13.30, Arial 13.40), and MsWordCompGridMetrics, set on documents imported from Word (DocumentSettings.__libreOfficeMsWordGridMetrics), grows the box of a face in the OS/2 Far East code-page class by 27% of its height, all above the ascent (12 pt Meiryo 22.85 pt with baseline 17.55 pt below the top, MS Mincho 15.20/13.50, Hiragino Sans 22.85/15.40 and without the gap 15.20/13.75; Meiryo 10, 12 and 24 pt and MS Mincho 24 pt keep the 1.27 factor, truncated to twips; Arial, Liberation Serif and Osaka unchanged; it follows the painting face, not the East Asian slot). One-parameter probes on a DOCX-converted Meiryo control isolated MsWordCompGridMetrics as the trigger; grid, styles and fonts do not change it.',
});

/** Line grid cells of a model source with `__plainFontLineBoxes`; DOCX
 * keeps WORD_EAST_ASIAN_GRID_LINE_ALLOCATION and WORD_LATIN_DESIGN_GRID_CELLS. */
export const LIBREOFFICE_GRID_LINE_CELLS = defineCompatibilityRule({
  id: 'libreoffice-grid-line-cells',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'odt-grid-line-cells',
    application: 'LibreOffice',
    version: '26.8.2.2',
    platform: 'macOS (headless PDF export)',
  },
  description: 'LibreOffice takes the line as it would be without the grid (LIBREOFFICE_FONT_LINE_BOX: the largest ascent and the largest descent of all its parts, whatever their script, raised and lowered text and pictures included, the anchor of a floating object not, the line gap below the text unless AddExternalLeading is off, never the 27% of MsWordCompGridMetrics), counts the whole grid lines that hold it and centres it there. So 20 pt Times New Roman (23.0 pt) beside 20 pt MS Mincho (20.0 pt) takes two lines of a 20 pt grid, as it does alone. Exception: a paragraph without content that is aligned to the start of the line and has no minimum or fixed line height takes one grid line whatever its font size; with any other alignment, or with a bookmark in it, its mark counts as text. Evidence: 440 paragraphs in Times New Roman, Arial, MS Mincho, Hiragino Mincho, Hiragino Sans and Meiryo at 10 to 28 pt (Latin, Asian and mixed lines, mixed sizes, superscripts, subscripts, raised text, inline pictures) on a 20 pt grid of the modes line and both, with MsWordCompGridMetrics and AddExternalLeading on and off, and 210 paragraphs without content in 22 forms, and 72 lines with a character or paragraph anchor before the text. Only the body has the grid, its tables included; headers, footers, notes and text boxes have none. Not covered: vertical text, which keeps its own cell count; a reduced superscript or subscript, which counts with the box of its full size there; a proportional line height above 100%, which adds that share of the font\'s own line below the cells; and the square page mode (style:default-page-layout without style:layout-grid-standard-mode="true"), where paragraphs and tables also start on a line of the page\'s grid. Documents imported from Word are in standard mode.',
});

/** LIBREOFFICE_GRID_LINE_CELLS: whether a paragraph without content takes one
 * grid line whatever the size of its mark. */
export function libreOfficeEmptyLineIsOneCell(paragraph: Readonly<{
  alignment?: string | null;
  numbering?: unknown;
  bookmarks?: readonly string[];
}>, lineSpacing: Readonly<{ rule: string }> | null | undefined): boolean {
  void LIBREOFFICE_GRID_LINE_CELLS;
  return (paragraph.alignment == null || paragraph.alignment === 'left' || paragraph.alignment === 'start')
    && !paragraph.numbering && !paragraph.bookmarks?.length && (lineSpacing == null || lineSpacing.rule === 'auto');
}

/** A face's own normal line, LIBREOFFICE_FONT_LINE_BOX: em ratios of the
 * ascent above the baseline, the descent below it and the line gap. Inputs are
 * design units; `typo` is given only when fsSelection USE_TYPO_METRICS is
 * set. The gap stays signed; the projection treats a negative gap as none
 * (unmeasured). */
export function libreOfficeNormalLine(metrics: Readonly<{
  unitsPerEm: number;
  hhea: readonly [ascent: number, descent: number, lineGap: number];
  win?: readonly [ascent: number, descent: number];
  typo?: readonly [ascent: number, descent: number, lineGap: number];
}>): Readonly<{ normalAscentRatio: number; normalDescentRatio: number; normalLineGapRatio: number }> | undefined {
  const { unitsPerEm, hhea, win, typo } = metrics;
  if (!(Number.isFinite(unitsPerEm) && unitsPerEm > 0)) return undefined;
  let [ascent, descent, gap] = hhea[0] >= 0 && hhea[1] <= 0 ? [hhea[0], -hhea[1], hhea[2]] : [0, 0, 0];
  if (ascent === 0 && descent === 0 && win) [ascent, descent, gap] = [win[0], win[1], 0];
  if (typo && typo[0] >= 0 && typo[1] <= 0) [ascent, descent, gap] = [typo[0], -typo[1], typo[2]];
  if (![ascent, descent, gap].every(Number.isFinite) || !(ascent + descent > 0)) return undefined;
  return Object.freeze({
    normalAscentRatio: ascent / unitsPerEm,
    normalDescentRatio: descent / unitsPerEm,
    normalLineGapRatio: gap / unitsPerEm,
  });
}

/** The face's own normal line from its tables (LIBREOFFICE_FONT_LINE_BOX
 * selects hhea, OS/2 typo or usWin), carried beside Word's projection. */
export function openTypeNormalLine(openType: OpenTypeLineMetrics): ReturnType<typeof libreOfficeNormalLine> {
  return libreOfficeNormalLine({
    unitsPerEm: openType.unitsPerEm,
    hhea: [openType.hheaAscent, openType.hheaDescent, openType.hheaLineGap],
    ...(openType.winAscent !== undefined && openType.winDescent !== undefined
      ? { win: [openType.winAscent, openType.winDescent] as const } : {}),
    ...(openType.useTypoMetrics && openType.typoAscent !== undefined && openType.typoDescent !== undefined
      ? { typo: [openType.typoAscent, openType.typoDescent, openType.typoLineGap ?? 0] as const } : {}),
  });
}

/** A face's geometry for a `libreOfficeLineBoxes` producer, from its own
 * tables only: the plain hhea box (the projection of the producer's
 * grid-snapped lines, as the catalogue gives it) as the base geometry, and the
 * face's normal line, from which unsnapped lines project
 * LIBREOFFICE_FONT_LINE_BOX. Neither reads the OS/2 code-page class or Word's
 * Far East box; OOXML documents never receive it, so their admission is
 * unchanged. A face whose hhea gives no plain box (an empty hhea, sized by
 * usWin or typo) takes its LibreOffice box for grid lines too. Undefined
 * without a normal line. */
export function libreOfficeProducerLineMetric(
  openType: OpenTypeLineMetrics,
  unicodeRanges: readonly (readonly [number, number])[] | undefined,
): Omit<ResolvedFontMetric, 'family'> | undefined {
  const normal = openTypeNormalLine(openType);
  if (!normal) return undefined;
  const plain = wordOpenTypeAutoLineRatios({ ...openType, farEastCodePage: false }) ?? libreOfficeLineBox(normal);
  // Word's own box of a Far East face, for the lines that keep Word's
  // projection (vertical text, __libreOfficeMsWordGridMetrics).
  const word = openType.farEastCodePage === true
    ? wordOpenTypeAutoLineRatios({ ...openType, farEastCodePage: true }) : null;
  return {
    ...(openType.farEastCodePage == null ? {} : { farEastCodePage: openType.farEastCodePage }),
    lineHeightRatio: plain.lineHeightRatio,
    designAscentRatio: plain.designAscentRatio,
    designDescentRatio: plain.designDescentRatio,
    ...normal,
    ...(word ? {
      wordLineHeightRatio: word.lineHeightRatio,
      wordAscentRatio: word.designAscentRatio,
      wordDescentRatio: word.designDescentRatio,
    } : {}),
    ...(unicodeRanges === undefined ? {} : { unicodeRanges }),
    ...(openType.hasEastAsianCmap ? { eastAsianLineHeightRatio: plain.lineHeightRatio } : {}),
  };
}

/** Document settings that change LIBREOFFICE_FONT_LINE_BOX (settings.xml):
 * AddExternalLeading (the face's line gap below the text, or none) and
 * MsWordCompGridMetrics (a Far East face's box grows by 27% above it). */
export interface LibreOfficeLineBoxOptions {
  readonly externalLeading: boolean;
  readonly msWordGridMetrics: boolean;
}

/** Share of a Far East face's line height that MsWordCompGridMetrics adds
 * above its ascent (LIBREOFFICE_FONT_LINE_BOX evidence: 12/18/36 pt boxes
 * become 15.20/22.85/45.70 pt, the 27% truncated to whole twips). */
export const LIBREOFFICE_MS_WORD_GRID_EXTRA = 0.27;

/** LIBREOFFICE_FONT_LINE_BOX projection of a face's normal line. */
export function libreOfficeLineBox(normal: Readonly<{
  normalAscentRatio: number; normalDescentRatio: number; normalLineGapRatio: number;
}>, options: LibreOfficeLineBoxOptions = { externalLeading: true, msWordGridMetrics: false },
farEast = false): Readonly<{ lineHeightRatio: number; designAscentRatio: number; designDescentRatio: number }> {
  const designDescentRatio = normal.normalDescentRatio
    + (options.externalLeading ? Math.max(0, normal.normalLineGapRatio) : 0);
  const height = normal.normalAscentRatio + designDescentRatio;
  const extra = options.msWordGridMetrics && farEast ? height * LIBREOFFICE_MS_WORD_GRID_EXTRA : 0;
  return Object.freeze({
    lineHeightRatio: height + extra,
    designAscentRatio: normal.normalAscentRatio + extra,
    designDescentRatio,
  });
}

export const WORD_RUBY_LINE_ASCENT = defineCompatibilityRule({
  id: 'word-ruby-line-ascent',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/ruby-hpsraise-render.test.ts#hpsRaise $raise pt with an 8pt guide over 12pt base text',
  },
  description: 'Windows Word 16.0 build 16.0.20430 #1885 controls: Latin (Arial 10pt), MS Mincho 10.5pt and ruby-only lines with MS Mincho guides at hps 6/10/14/20 (3-10pt), hpsRaise 0/10/18/20/24/28/30/38 and base 10/20pt, under single, auto 1.5, exact 18 and atLeast 18 spacing. ECMA-376 section 17.3.3.12 defines hpsRaise as the distance between base and guide text; Word places the guide baseline hpsRaise above the base baseline and the line ascent is max(base ascent, hpsRaise + guide size), over the base line descent (an MS Mincho base keeps its Far-East 1.3 em box sides). Automatic multiples pin the baseline to the top like text lines, exact 18pt lines keep four fifths, and atLeast lines keep the line descent above the bottom. Every measured line matches within 0.3pt. Yu Mincho controls agree where the host has the face; a missing face uses its painting fallback (LIBRARY_ABSENT_FACE_FALLBACK_LINE_BOX). Ruby without hpsRaise is unmeasured and keeps the retained ink-derived additive reserve.',
});

export const WORD_KERN_THRESHOLD_AUTHORITY = defineCompatibilityRule({
  id: 'word-kern-threshold-authority',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'kern-threshold-and-general-punctuation-slots',
    application: 'Microsoft Word',
    version: '16.113.3',
    platform: 'macOS 27.0',
  },
  description: 'ECMA-376 §17.3.2.19 makes the resolved style-cascade w:kern threshold authoritative: absence at every level disables kerning and size below the threshold disables it. In 56 informative mode-15 controls (42 boundary rows and 14 calibrations), Word additionally disables a zero threshold; positive thresholds below/equal/above 8–20pt run sizes follow the size comparison, independently of enableOpenTypeFeatures. Twelve null-adjustment controls cannot identify the switch. In mode 15, same-face T + U+0020 across identically formatted source runs retains the font pair adjustment. Windows Word 16.0.20527 controls (Times New Roman and Arial 12pt lines of AV/To/Ta/Wa/LT/Yo letter pairs and of space pairs, explicit w:kern 0 against 2 and absent, styles part absent, without w:kern, or with a docDefaults w:kern 2) show the same zero-disables behaviour with the compatibility mode omitted as in mode 15: every explicit-zero line equals its unkerned control while the threshold-2 lines kern. Modes 11, 12 and 14 were not measured separately for a zero threshold; because the omitted mode and mode 15 agree, an explicit zero disables kerning for content text in every mode. Numbering glyphs and paragraph marks have no measured zero-threshold evidence and retain the previous comparison in every mode. There is no new Office observation for direct letter-pair splits, changed formatting/fonts, explicit w:spacing, other compatibility modes, or unadjusted positive-threshold flag comparisons. Separately, library policy acquires formatting-only source splits as one text sequence in every mode (run-split-invariance.test.ts), preserving semantic run units and independently scoped substitute faces; this invariance is not a broader Office compatibility claim. Three fit contradictions and one flag-dependent break do not establish a different kerning switch or a shaping-table preference. The zero-disables extension is observed Word behaviour beyond the normative positive-threshold rule; no font-specific amount is inferred. Pair kerning that involves U+0020 follows WORD_KERNED_SPACE_PAIRS.',
});

/** Threshold is already resolved by the parser (including explicit zero).
 * WORD_KERN_THRESHOLD_AUTHORITY supplies the zero-disables extension for
 * content text in every compatibility mode (measured with the mode omitted
 * and in mode 15). Generated numbering glyphs and paragraph marks pass
 * `zeroThreshold: 'size-comparison'`: they have no measured zero-threshold
 * evidence and keep the previous size comparison.
 * The positive size comparison and absence default are ECMA-376 §17.3.2.19.
 * Compare declared size, before small-caps/super/subscript paint transforms. */
export function wordKerningApplies(
  fontSizePt: number,
  thresholdPt: number | null | undefined,
  zeroThreshold: 'disables' | 'size-comparison' = 'disables',
): boolean {
  return thresholdPt != null && fontSizePt >= thresholdPt
    && (thresholdPt > 0 || zeroThreshold === 'size-comparison');
}

export const WORD_KERNED_SPACE_PAIRS = defineCompatibilityRule({
  id: 'word-kerned-space-pairs',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'kerned-space-pairs',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'When kerning applies (WORD_KERN_THRESHOLD_AUTHORITY), Word applies the font pair adjustments of pairs that contain U+0020 exactly like letter pairs. Windows Word controls, Times New Roman and Arial at 12 and 30pt, w:kern 2 against absent and 0, compatibility mode omitted and 15, left-aligned single lines of twelve (12pt) or four (30pt) repetitions of "x A ", "A x ", "x Y ", "x T ", "L x ", "\u2019 x " and "x B ": with kerning the space+A, A+space, space+T, space+Y, L+space and \u2019+space pairs all tighten (a 12pt Times New Roman "x A " line spans 229.4pt against 244.9pt unkerned, Arial 229.3pt against 244.6pt, both by the fonts\' -113/2048 em pairs), the "x B " lines, which hold no space pair, are unchanged, and an explicit zero threshold removes every pair. Library projection: a word piece is measured together with its trailing spaces, so the pair between a glyph and the following space is already part of that measurement. Two seams are not: the last space of one piece before the first glyph of the next piece on the same line, acquired by measuring the two pieces joined through the text measurement service, and a glyph and space that §17.3.2.26 font slots split into separate pieces of one face (U+2019 in the highAnsi slot before an ascii space), which the service shapes slot by slot, so the pair is measured from that face as the two glyphs against their isolated advances. Either amount comes from the selected face (never a constant) and is charged to the following piece\'s leading edge wherever that piece\'s advance is used: line fitting, the visible prefix before hanging punctuation, hyphen and optional-hyphen prefix admission, the width a kinsoku retraction keeps, right/center/decimal and positional tab cells, max-content sizing, committed width and painted glyph origins. The pair adjusts the advance of the seam\'s first character, so under WORD_CONDENSED_SPACING_ADVANCE_FLOOR it is folded into that character\'s committed contextual advance before its zero floor (max-content sizing keeps such seams, font-slot seams, every seam bounded lines leave unkerned and every kerned change of source sequence between pieces, so it gives each pair the same owner and kerns no excluded seam), and no piece is charged more than its own advance. Scope, library policy where unmeasured: both pieces in one identically formatted source text sequence, horizontal non-complex left-to-right Latin text of one face, size, weight and style with kerning applying to both; a change of face, size or any other formatting across the space, a size below the threshold, a character-grid snapped cell, fitText, any piece of a ruby run, a tate-chu-yoko cell, vertical or right-to-left text takes no cross-space pair (Word with differing faces or sizes across a space was not measured). A piece that starts a line takes no pair with the space ending the previous line; the line-end space keeps its pair with the glyph before it inside the hanging space (WORD_LINE_END_SPACE_HANGS), also when a font slot split them, so the visible prefix keeps its natural advance for fitting and alignment. Justification distributes its slack on top of the kerned natural advances; mode-15 justified compression already acquired this pair at its word boundaries (WORD_JUSTIFIED_INTERWORD_COMPRESSION). Modes 11, 12 and 14 were not measured; letter-pair kerning is not mode-gated either, so the pair applies in every mode. The amount is whatever the host face and the browser shaping yield: on macOS, Chromium shaping does not apply the space pairs of the Times New Roman 5.01 face (they are present in its legacy kern table), so those lines remain unkerned there, while macOS Arial reproduces the Word spans.',
});

export const WORD_ARABIC_PAIR_KERNING = defineCompatibilityRule({
  id: 'word-arabic-pair-kerning',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/arabic-kerning.test.ts#kerns Arabic text whatever w:kern says',
  },
  description: 'Windows Word 16.0 build 16.0.20430 #1850 controls with the Arabic supplemental fonts installed: "Z <Arabic run> X" paragraphs at 14pt in Sakkal Majalla, Traditional Arabic, Simplified Arabic, Arabic Typesetting, Arial, Times New Roman and Tahoma, three texts, w:kern absent/0/2/40 and enableOpenTypeFeatures off/on. Every Arabic run width is identical across all eight settings, and for the four faces whose GPOS kern feature has Arabic pairs it equals HarfBuzz shaping with kerning (within 0.15pt) rather than without (1.4-4.8pt wider), measured on the same Windows font files. Word therefore applies pair kerning to Arabic text unconditionally; ECMA-376 section 17.3.2.19 w:kern governs the other scripts (WORD_KERN_THRESHOLD_AUTHORITY). Arial, Times New Roman and Tahoma carry no Arabic kern pairs, so they cannot distinguish the rules. Only the Arabic script was measured; other complex scripts keep w:kern.',
});

/** WORD_ARABIC_PAIR_KERNING: Arabic-script text is always pair-kerned. The
 * decision is per measured group or segment (Arabic text sits in runs of its
 * own); a group that mixes in letters of another script is unmeasured. */
export function wordArabicTextKerned(text: string): boolean {
  void WORD_ARABIC_PAIR_KERNING;
  // Only Arabic-script letters were measured: text mixing in letters of
  // another script keeps the w:kern decision.
  return /\p{Script=Arabic}/u.test(text)
    && !/[^\p{Script=Arabic}\p{Script=Common}\p{Script=Inherited}]/u.test(text);
}

export const WORD_CURSIVE_LETTER_TRACKING = defineCompatibilityRule({
  id: 'word-cursive-letter-tracking',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-1981',
    application: 'Microsoft Word',
    version: 'Microsoft 365, December 2026',
    platform: 'Windows',
  },
  description: 'How w:spacing (ECMA-376 §17.3.2.35) applies to joined scripts, which the standard leaves open. Word shapes the run first and then adds the pitch to the advance of every glyph, on its left in right-to-left text, each advance stopping at zero. Joined forms and ligatures stay, and joins are not stretched: expanded letters part by the pitch, condensed ones overlap by it, and at -20 pt all of them end on one pen. The last letter has its pitch too. Evidence: glyph positions in PDFs of 24 pt words in Arial at 0, 1, 3, 6, -0.5, -1, -2, -6 and -20 pt; the same rule in Times New Roman, Arabic Typesetting, Urdu Typesetting, in Syriac and N\'Ko, at w:w 150% (the pitch is not scaled) and in tbRl sections. A ligature glyph takes one pitch: lam-alef, the word Allah in Arial, a three-letter ligature of Arabic Typesetting. An authored tatweel takes one, so expanded tatweels part into dashes. The kashidas of justification (14 pt, the three kashida types, 1, 3 and -0.5 pt) take none: one pitch follows the letter, then the kashidas run on to the next letter. Marks are glyphs as well: expanded, each takes a pitch and moves away from its base; condensed, their zero advance stays zero. Library: a lam-alef counts one pitch in layout and paint; other ligatures count one per letter in layout, which does not see the glyphs of a face, and marks take none, which keeps them on their base.',
});

export const WORD_NUMBERING_MARKER_FIRST_LINE_UNION = defineCompatibilityRule({
  id: 'word-numbering-marker-first-line-union',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'numbering-marker-font-size-line-box-matrix',
    application: 'Microsoft Word',
    version: '16.113.2 and 16.113.3',
    platform: 'macOS 27.0',
  },
  description: 'In a non-grid paragraph with 1.15 automatic spacing, a text marker participates in the first-line ascent/descent union. Relative to a marker-free control, 8, 14, and 20 pt markers added 0, 1.68, and 7.68 pt to the line advance; changing the marker alone shifted subsequent paragraph baselines by the same amount. Added automatic leading follows the body text single-line height rather than scaling the taller marker box. A further 108-case Word matrix used three Latin body faces at 9 and 12 pt with smaller, larger, same-size, bold, and symbol-face markers. All 36 paired omitted-spacing and explicit-auto1 controls had identical marker-added advance; a 9 pt body with a same-size symbol-face marker gained about 0.72 pt in both modes. These controls support implicit marker participation, including a different marker face. They do not establish portable face identity or exact PDF baseline quantization. Library allocation uses the same selected-resource/reference vertical admission as body text, separately from Canvas advance and ink; pixel-rounded Canvas marker sides cannot inflate an otherwise precise same-face line. Exact spacing, ruby, wrapping floats, picture markers, and continuation lines are outside the measured scope. Windows Word 16.0 build 16.0.20430 #1884 controls supersede the descent part for the selected Windows rule: with 6-20pt Symbol bullets and Arial numbers over Arial 10pt and Times New Roman 12pt text, auto 1/1.5/2 and atLeast 18/30/60, the marker raises the first line by its ascent (with line gap) only and the next line follows one text line below, so the marker descent and single-line height do not enter the union. atLeast lines use the same union, and wrapping floats do not suspend it (#1883 controls). An empty item\'s text marker joins its mark line the same way and the whole box follows an automatic multiple. On a line grid the raised box is the line\'s own box: it counts the grid cells and is what must fit at a page bottom. Windows Word 16.0.20625 controls (Calibri 11pt on an 18pt grid, modes 14 and 15, automatic 1.0, 1.15 and 1.5, 20 page starts each) give lines with a 16pt decimal label two cells, 36pt, at every multiple, and lines with a 12pt label one cell but an earlier page end at 1.5; without the union 101 of these 160 pages differ. atLeast lines and empty items on a grid are unmeasured and keep the text\'s box. In a vertical section the label\'s box is centred on the line\'s axis as a run\'s is (WORD_VERTICAL_LINE_CENTRED_BOX), so only the part of its half that exceeds the head half of the text\'s single line raises the line, on and off a grid, and the tail half does not take part: Windows Word 16.0.20625 controls (tbRl, 168 pages of three two-line items; MS Mincho 10.5 and 13pt and Times New Roman 12pt text; Times New Roman, MS Mincho and Symbol labels of the text\'s size and of 14 to 20pt; automatic 1.0 and 1.5; modes 14 and 15; with and without an 18pt grid) keep an item with a label of the text\'s size and face at the text\'s own lines, and a 20pt Times New Roman label adds 5.2pt to a 14.1pt MS Mincho line, or the second 18pt cell. tbLrV follows tbRl by the same box (measured without a grid on nine pages with labels of the 10.5pt text\'s size and, at automatic 1.0 and atLeast 18, 24 and 30pt, on five with 16 and 20pt labels); frames and cells that turn their text keep the earlier paths.',
});

/** WORD_NUMBERING_MARKER_FIRST_LINE_UNION: Windows Word 16.0 controls
 * (2026-10-23) give identical body baselines in omitted/12/14/15 modes across
 * 78 cases: Ubuntu 12pt, Arial 10pt and Times New Roman 12pt bodies; Symbol,
 * Wingdings, Courier New and Arial markers at 6/12/20pt; auto 1.15/1.5, with
 * atLeast/exact 18pt counterexamples. A marker can raise the first ascent,
 * but its descent does not increase the step to the continuation/successor.
 * Mode 11, which a Word 97-2003 document has, follows (2026-12-23): the same
 * list in modes 11 and 12 has equal baselines in 36 cases, Arial 10pt and
 * Times New Roman 12pt bodies with no marker or Symbol 10/20pt, Wingdings
 * 14pt and Courier New 12/16pt ones, auto 1/1.15 and atLeast 18pt. No marker
 * descent, up to that of the 16pt one, moves the second line of an item.
 * This extends the earlier mode-15 observation, not an ECMA line-box formula.
 * The caller retains eligibility: only mode 15 admits floats and atLeast;
 * legacy atLeast participation remains unsupported despite the new controls.
 * Other modes and ruby/fixed-line exclusions keep their existing policy.
 * Gates: DocxCompatProfile.textMarkerKeepsBodyDescent and
 * textMarkerFirstLineUnionMode15.
 */

export const WORD_PICTURE_BULLET_LINE_PARTICIPATION = defineCompatibilityRule({
  id: 'word-picture-bullet-line-participation',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'picture-bullet-line-height-matrix',
    application: 'Microsoft Word',
    version: '16.0',
    platform: 'Windows',
  },
  description: 'Issue #1882 controls: DOCX picture bullets (15 and 2.25 pt displayed, and 30, 7.5, 20 and 83 pt size variants) and their Word-saved DOC (40 and 6 pt), Arial 10 and 24 pt text, single, 1.5 and 2.0 automatic, atLeast 18/60 pt and exact 18 pt spacing, 18 and 24 pt line grids with 10.5 pt MS Mincho text, a ruby line, empty list items, and a square-wrapped float. ECMA-376 §17.9.20 defines the picture as the bullet but not its line allocation. The bullet bottom stands on the first baseline. It joins the first line as an inline picture of its displayed height: the ascent is the larger of text ascent and bullet height; automatic multiples add only the text single-line leading (natural + single times (m - 1)); atLeast keeps the larger of the authored minimum and the natural box; a ruby line forms one union with it. Exact spacing ignores it: tall and short bullets, text and empty items all keep the same 18 pt box and a baseline 14.1-14.3 pt below its top, and the bullet overflows above. On an East Asian grid line the bullet counts cells together with the text below the baseline: a 15 pt bullet over 10.5 pt text takes two 18 pt cells (baseline centred at 96.0 pt) and one 24 pt cell; a Latin line keeps its natural box (15 pt bullet, Arial 10 pt: one 18 pt cell). An empty item takes the bullet height as its mark ascent and the whole box follows the line rule (40 pt bullet, 10 pt mark: 42.1, 63.3 and 84.3 pt at 1, 1.5 and 2; atLeast 42.1 and 60 pt; 3 cells of 18 pt). In a document with East Asian text the mark beside a bullet keeps its non-East-Asian face: a 15 pt bullet over a 10.5 pt Arial/MS Mincho mark fills one 18 pt cell with the Arial descent (baseline 87.35 pt), where the 1.3 em East Asian box would take two. Under 1.5 and 2.0 automatic multiples an empty item draws the bullet at the top of the box (15 and 40 pt bullets start at the line top; 2.25 and 6 pt ones stand at the mark ascent), the paint rule of word-auto-multiple-baseline-pin; pagination keeps the centred trailing-mark metric. Numbered-line baselines under atLeast/exact, float-wrapped list items and ruby line height are separate pre-existing differences (#1884, #1883, #1885).',
});

export const WORD_EAST_ASIAN_GRID_LINE_ALLOCATION = defineCompatibilityRule({
  id: 'word-east-asian-grid-line-allocation',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'word-font-metrics-resource-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'Across eight East-Asian resources, six sizes, and no-grid/grid/useFELayout variants, Word allocated grid cells from the selected face line height, rounding up to whole pitches. Historical Word for Mac evidence from a later controlled font-table intervention found that OS/2 code-page bits 17–20, rather than cmap/script alone, selected the 1.3-times-hhea line box. The grid-cell rule takes the resulting height as input; it does not itself classify the face. Mixed rFonts slots also prevent a family-wide Latin override. Windows Word 16.0 build 16.0.20430 retest: The whole-pitch rounding pattern is retained, but Yu Gothic single-line height differs from the recorded Mac hhea-based formula. At size/pitch 8/12, 12/20 and 20/30pt, that formula predicts 12/20/30pt grid allocations; Windows produces 24/40/60pt. Snap-disabled Yu Gothic steps are about 13.4/20.1/33.4pt at 8/12/20pt, versus Mac-formula heights 11.46/17.19/28.65pt. MS Mincho, MS Gothic and Meiryo allocations agree with the Mac formula in this sweep. Adjudication (2026-10-16): use each selected host face\'s OS/2 usWin ascent/descent for the bits 17–20 class, with 0.15 times their sum added to each side; use Windows output when identical vertical data differs across Office platforms. The tested Mac Office and Windows PDF Yu Gothic faces have hhea=(1802, -455, 1024), usWin=(2017, 619), UPM=2048: 1.6732421875em yields 24/40/60pt cells at size/pitch 8/12, 12/20, 20/30pt. MS Mincho, MS Gothic and Meiryo have equal hhea/usWin boxes and retain their allocations. Mac hhea evidence remains historical; mixed slots and absent exact-source Mac PDFs still limit the platform comparison. No viewer-OS or font-name branch is introduced. Missing usWin declines projection, and other faces retain signed hhea leading.',
});

export const WORD_TABLE_CELL_IGNORES_GRID_RIGHT_INDENT_ADJUSTMENT = defineCompatibilityRule({
  id: 'word-table-cell-ignores-grid-right-indent-adjustment',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'table-cell-adjust-right-indent-width-position-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'In the observed linesAndChars matrix, paragraphs inside fixed-width table cells retain the same line breaks for omitted (default true) and explicit-false w:adjustRightInd across four boundary widths and both left/right cell positions. Scope this Word-only exception to table-cell containers; ordinary body paragraphs retain the ECMA-376 §17.3.1.1 adjustment.',
});

export const WORD_SNAP_TO_CHARS_EAST_ASIAN_CELL_FIT = defineCompatibilityRule({
  id: 'word-snap-to-chars-east-asian-cell-fit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'snap-to-chars-east-asian-cell-fit-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'For snapToChars, Word centers each East-Asian grapheme independently in the smallest whole number of character-pitch units that contains its natural advance. A grapheme that fits uses the one-unit placement described by [MS-OI29500] §2.1.534; an undersized authored pitch expands only that grapheme to additional units.',
});

export const WORD_SNAP_TO_CHARS_SCRIPT_BLOCK_ALLOCATION = defineCompatibilityRule({
  id: 'word-snap-to-chars-script-block-allocation',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.534',
  },
  description: 'Allocate snapToChars Latin text in contiguous blocks centered across the required grid units, complex-script blocks from their leading edge, and East-Asian graphemes independently by character cell.',
});

/** Word compatibility projection governed by
 * {@link WORD_SNAP_TO_CHARS_EAST_ASIAN_CELL_FIT}. */
export function wordSnapToCharsEastAsianCellCount(
  naturalAdvancePt: number,
  pitchPt: number,
): number {
  if (!(pitchPt > 0) || !Number.isFinite(naturalAdvancePt)) return 1;
  return Math.max(1, Math.ceil(Math.max(0, naturalAdvancePt) / pitchPt - 1e-9));
}

/** Compatibility projection governed by
 * {@link WORD_TABLE_CELL_IGNORES_GRID_RIGHT_INDENT_ADJUSTMENT}. */
export function wordContainerAllowsGridRightIndentAdjustment(
  insideTableCell: boolean,
): boolean {
  return !insideTableCell;
}

export const WORD_GRID_RIGHT_INDENT_PITCH_ALIGNMENT = defineCompatibilityRule({
  id: 'word-grid-right-indent-pitch-alignment',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'grid-right-indent-character-pitch-boundary-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'For body paragraphs whose ECMA-376 §17.3.1.1 adjustment is enabled on a linesAndChars character grid, Word removes from the line the remainder of the unindented available width over the character pitch, then applies the paragraph indents. The observed matrix covers exact and non-exact widths, zero and negative charSpace, explicit opt-out, line-only control, both physical indent sides, and the separately registered table-cell exception. Windows Word 16.0.20527 controls (issue #2152: w2152 and w2152b, 84 documents, 258 labelled lines; MS Mincho 9-14pt text, charSpace -1024/0/1024/4096, Normal 10/10.5/12pt, text widths 450/481.9/500pt, left/right/both indents, adjustRightInd off) apply the reduction with the compatibility mode absent or below 15 only: the line loses the remainder of the section text width over the pitch whatever the paragraph indents, and every pre-15 case of a document with a styles part matches. A document without a styles part is set by Word with the Normal size of its installed template (10.5pt on the measured host) instead of the 10pt ECMA-376 default; that host-dependent value is not emulated. In mode 15 no case is reduced (for example 40 MS Mincho 12pt characters on a 481.9pt line with a 10.5pt pitch, where the reduction allows 39).',
});

// {@link WORD_GRID_RIGHT_INDENT_PITCH_ALIGNMENT} applies in the modes of
// DocxCompatProfile.gridRightIndentPitchAlignment.

/** Word compatibility projection governed by
 * {@link WORD_GRID_RIGHT_INDENT_PITCH_ALIGNMENT}. */
export function wordGridRightIndentAdjustmentPt(
  availableWidthPt: number,
  pitchPt: number,
): number {
  if (!(pitchPt > 0) || !Number.isFinite(availableWidthPt) || availableWidthPt <= 0) {
    return 0;
  }
  const remainder = ((availableWidthPt % pitchPt) + pitchPt) % pitchPt;
  const epsilon = 1e-9;
  return remainder <= epsilon || pitchPt - remainder <= epsilon ? 0 : remainder;
}

export const WORD_SNAP_TO_CHARS_CELLS_FILL_WIDTH = defineCompatibilityRule({
  id: 'word-snap-to-chars-cells-fill-width',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'snap-to-chars-cell-width-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.6.5 gives the cell of a snapToChars grid as the Normal font size plus w:charSpace and does not say what becomes of the width that is left beside the last whole cell. In compatibility mode 15 Word shares it out: a cell is the width of the text over the number of whole cells that fit in it. That width is the one of the text column or of the content of the table cell, without the paragraph indents: with 10pt cells 468pt hold 46 of 10.17pt, also in a paragraph indented by 13 and 7.5pt or on its first line only, three columns of 146.5pt hold 14 of 10.46pt each and a 207.3pt table cell 20 of 10.37pt. In mode 14 and in a w:bidi paragraph the cell keeps its nominal width; a horizontal text box that wraps fills its width in both modes (turned boxes and tables inside a box are unmeasured in mode 14 and keep the nominal width there). The cells of a text box that does not wrap (wrap none, resized to its text or not) do not follow its stored width: they are nominal in mode 14 and in mode 15 fill the widest band the box may take, the text column less the insets. This library sets them at the nominal width in mode 15 too, a difference of 0.12pt per cell at most in the controls; a vertical box that does not wrap is unmeasured and takes the nominal cell as well. Windows controls (162 sections, one width each from 200 to 612.35pt; Normal 10 and 10.5pt, text of 9, 10 and 10.5pt, charSpace -1024, 0, 21, 2048, 4096 and 7000; left and justified; one to three columns, indents and table cells; modes 14 and 15) follow this within 0.05pt per cell, and so do the 127 lines of another control in mode 15 (10pt cells in 468pt, among them lines beside floats, text frames of 137 to 144pt and a text box of 300pt), whose four w:bidi lines stand in cells of 10pt. In 28 inline boxes with wrap none (3, 5 and 7 characters, stored widths of 23 to 104.5pt, insets 0 and 7.2pt) in a column of 500pt the cells are 10.0pt in mode 14 and in mode 15 without insets (500/50), and 10.12pt in mode 15 with insets of 7.2pt (485.6/48), whatever the stored width; 16 boxes that wrap, 95 to 137.3pt wide, fill their width in modes 14 and 15 (10 of 10.44pt in 104.5pt). Modes 11, 12 and an omitted one are taken with mode 14; headers, notes and vertical text are not measured and follow the same rule.',
});

/** The cell of a snapToChars grid of `pitchPt` in text `widthPt` wide
 * ({@link WORD_SNAP_TO_CHARS_CELLS_FILL_WIDTH}). */
export function wordSnapToCharsCellPt(widthPt: number, pitchPt: number): number {
  const cells = Math.floor(widthPt / pitchPt + 1e-9);
  return cells >= 1 && Number.isFinite(cells) ? widthPt / cells : pitchPt;
}

export const WORD_HANGING_TAB_SAME_POSITION_PRECEDENCE = defineCompatibilityRule({
  id: 'word-hanging-tab-same-position-precedence',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'hanging-indent-authored-tab-collision-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'When the implicit tab created by a hanging indent shares its coordinate with an authored center, end, or start stop, Word resolves one advancing stop at that coordinate using the authored alignment. An authored bar remains an independent drawing rule, so the implicit advancing stop survives beside it. If center/end alignment would place following text before the current pen, the tab contributes zero advance.',
});

/** Compatibility projection governed by
 * {@link WORD_HANGING_TAB_SAME_POSITION_PRECEDENCE}. */
export function wordAuthoredTabReplacesImplicitHangingStop(
  alignment: TabStop['alignment'],
): boolean {
  return alignment !== 'bar' && alignment !== 'clear';
}

export const WORD_RTL_DECIMAL_TAB_PHYSICAL_ALIGNMENT = defineCompatibilityRule({
  id: 'word-rtl-decimal-tab-physical-alignment',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'rtl-decimal-tab-run-boundary-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'For LTR numeric cells embedded in a bidi paragraph, Word aligns the physical left edge of the first halfwidth period to the decimal stop across source-run boundaries. When no period exists, it aligns the numeric cell\'s physical right edge to the stop.',
});

export const WORD_DECIMAL_TAB_SEPARATOR_RESOLUTION = defineCompatibilityRule({
  id: 'word-decimal-tab-separator-resolution',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.556',
  },
  description: 'Use the first explicit halfwidth period as the decimal-tab alignment point; when absent, use the implicit separator after the final digit of the first Unicode decimal-number sequence.',
});

export const WORD_USE_FE_LAYOUT_INHERITED_GRID_MINIMUM = defineCompatibilityRule({
  id: 'word-use-fe-layout-inherited-grid-minimum',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'use-fe-layout-visible-script-grid-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'With useFELayout enabled, a visible Latin line with a resolved eastAsia font axis participates in Far East grid metrics even when w:rFonts@hint is absent; inherited automatic spacing keeps the larger of its whole-cell design allocation and one grid pitch multiplied by the inherited spacing value. The cells of a line without East Asian text count from the single line of the face that draws it, not from the eastAsia axis or the 1.3 em East Asian line: Windows Word 16.0.20625 puts Georgia of 14pt at 1.67 lines and 44pt at 3.5 lines at 30 and 63pt on an 18pt grid, where 1.3 em would give 36 and 72pt. A face with no admitted design line counts from its measured box; a face the document records as Far East keeps the 1.3 em line.',
});

export const WORD_USE_FE_LAYOUT_EMPTY_MARK_GRID_ALLOCATION = defineCompatibilityRule({
  id: 'word-use-fe-layout-empty-mark-grid-allocation',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'use-fe-layout-empty-mark-grid-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'With useFELayout enabled, a content-less paragraph mark participates in Far East whole-cell document-grid allocation even when the document contains no literal East Asian text. Its face-specific Far East design height governs the cell count; exact spacing and snapToGrid=false remain the document-grid overrides named by ECMA-376 §17.6.5. Observed Word output gives signed atLeast spacing a discontinuous boundary on an active grid: negative values use their absolute magnitude as the mark advance, zero keeps the ordinary atLeast-zero advance regardless of inheritance source, and positive values retain whole-cell allocation.',
});

/** Compatibility projection governed by the useFELayout empty-mark allocation
 * and {@link WORD_GRID_SPECIFIED_LINE_CELLS}. The caller supplies the
 * ordinary line-spacing result and the mark's whole-cell grid allocation.
 * Exact spacing is the normative §17.6.5 override. Observed Word output gives
 * signed atLeast values an empty-mark-specific negative/zero/positive boundary. */
export function wordUseFeLayoutParagraphMarkGridAdvancePx(
  input: Readonly<{
    ordinaryAdvancePx: number;
    allocatedGridAdvancePx: number;
    atLeastZeroAdvancePx: number;
    lineSpacing: LineSpacing | null;
    gridAllocationActive: boolean;
    scale: number;
  }>,
): number {
  const {
    ordinaryAdvancePx,
    allocatedGridAdvancePx,
    atLeastZeroAdvancePx,
    lineSpacing,
    gridAllocationActive,
    scale,
  } = input;
  if (!gridAllocationActive) return ordinaryAdvancePx;
  if (lineSpacing?.rule === 'atLeast' && lineSpacing.value < 0) {
    return Math.abs(lineSpacing.value) * scale;
  }
  if (lineSpacing?.rule === 'atLeast' && lineSpacing.value === 0) {
    return atLeastZeroAdvancePx;
  }
  return lineSpacing?.rule === 'exact'
    ? ordinaryAdvancePx
    : Math.max(ordinaryAdvancePx, allocatedGridAdvancePx);
}

export const WORD_CONTIGUOUS_UNDERLINE_GEOMETRY = defineCompatibilityRule({
  id: 'word-contiguous-underline-geometry',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/layout/paragraph.test.ts#keeps a solid underline continuous across floating-precision retained run seams',
  },
  description: 'Adjacent compatible underlined source runs share one safe baseline and continuous authored cadence while style, color, and thickness boundaries remain distinct. Library policy, no Office measurement: numerical robustness of contiguous underline seams (PR #1463) that keeps the ECMA-376 §17.3.2.40 geometry; not an Office claim.',
});

export const WORD_INLINE_OBJECT_GRID_LINE_ALLOCATION = defineCompatibilityRule({
  id: 'word-inline-object-grid-line-allocation',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'inline-picture-grid-line-allocation',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'Word 16.0 build 20430 on Windows, compatibility mode 14, allocates a single-spaced inline-picture line to ceil(natural height / line pitch) whole cells and centers the object in the extra space. ECMA-376 §20.4.2.8 makes inline objects affect line height like glyphs; §17.6.5 and §17.3.1.32 define grid participation but not this tall-object rounding. Library policy reuses the existing grid allocation and centered baseline when inline pictures, charts or shapes supply the natural ascent and the font design height does not exceed that natural box, with automatic or omitted spacing. Smaller objects retain the taller text line\'s grid policy. Windows Word 16.0.20625 controls (18pt lines grid, modes 14 and 15 alike) give one statement: the line is the larger of an atLeast minimum, which is not rounded, and the whole cells that hold its natural height. That height is the union of the object with its raise (WORD_INLINE_OBJECT_POSITION; in vertical text WORD_VERTICAL_INLINE_OBJECT_AXIS) and the ascent and descent of the text in the line, Latin or East Asian; the mark of a line of pictures alone adds nothing. Evidence: 70 horizontal cases of a 20pt picture raised or lowered by 0 to 12pt, alone, with Latin text or before a tab, automatic 1.0 and 1.15 and atLeast 10 and 30pt; 144 horizontal cases of pictures and picture bullets of 20 to 50pt alone and beside Latin and East Asian text; 170 vertical cases of pictures 12 to 50pt across the line; the last two at single spacing and atLeast 10, 30 and 45pt. A 34pt picture beside 10.5pt MS Mincho takes 54pt, alone 36pt; at atLeast 45pt they take 54 and 45pt. Not measured: larger multiples. Other inline payloads reuse that allocation without claiming separately measured Office parity. Off-grid and snap-disabled lines and an atLeast minimum of zero retain their existing paths, and exact lines follow WORD_INLINE_OBJECT_EXACT_LINE; floating-anchor reference origins are independent. Evidence: issue #1674 / PR #1796 (a 221.2pt picture takes 240pt of grid).',
});

/** WORD_INLINE_OBJECT_GRID_LINE_ALLOCATION: whether the spacing leaves the
 * whole cells of a line whose height an inline object gives. */
export function wordInlineObjectGridLineAdmitted(
  lineSpacing: Readonly<{ rule: string; value: number }> | null | undefined,
): boolean {
  void WORD_INLINE_OBJECT_GRID_LINE_ALLOCATION;
  return lineSpacing == null || lineSpacing.rule === 'auto'
    || (lineSpacing.rule === 'atLeast' && lineSpacing.value > 0);
}

export const WORD_GRID_SPECIFIED_LINE_CELLS = defineCompatibilityRule({
  id: 'word-grid-specified-line-cells',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'grid-specified-line-cells',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'On an active line grid a text or empty-mark line with explicit automatic or atLeast spacing is as high as the larger of the whole cells its single line takes (word-east-asian-grid-line-allocation, WORD_LATIN_DESIGN_GRID_CELLS, WORD_EMPTY_MARK_DESIGN_GRID_CELLS) and the authored spacing: the multiple times the pitch, or the minimum in points, which is not rounded to cells. An atLeast value of zero takes the line off the grid: it keeps its natural height, also below one pitch. ECMA-376 Part 1 sections 17.6.5 and 17.3.1.32 add the pitch to each line and section 17.18.48 makes atLeast a minimum; none says how a line taller than the pitch combines with either. Windows Word controls, 18pt lines grid, 11 and 20pt Calibri text and empty marks, modes 12, 14 and 15 alike: automatic 1.5 gives 27 and 36pt, atLeast 18pt gives 18 and 36pt. Windows Word exports of existing documents agree in both scripts: MS Mincho 12pt at 1.5 on a 14.5pt grid takes 29pt, MS Gothic 14pt atLeast 5pt on a 14.3pt grid takes 28.6pt, HG Maru Gothic on an 18pt grid takes two cells at 14pt under 0.25 lines and one at 11pt under 0.75 lines, Georgia at 2, 2.17 and 3.5 lines takes 36, 39 and 63pt on an 18pt grid. The #1674 controls (WORD_SPECIFIED_TEXT_LINE_BOX) give 24pt for 10pt text and 40 or 60pt for 30pt text under atLeast 24pt on a 20pt grid. atLeast zero: MS Mincho and MS Gothic of 9 to 14pt step by exactly 1.3 em on 15.8 to 21.9pt grids, in table cells too. Library scope: a Latin face without an admitted design single line keeps its natural height above one pitch, as under single spacing, and the line is never lower than its natural height where Latin text, raised text or an inline object stands taller than the East Asian text whose cells are counted; the cells of such a mixed line were not measured. East Asian text in a face that cannot be resolved keeps the 1.3 em line at zero too; Latin text takes the measured font box. Negative atLeast values on text were not measured; such a line keeps its natural height above one pitch. Lines with ruby at zero were not measured.',
});

export const WORD_DEGENERATE_LINE_SPACING_SINGLE = defineCompatibilityRule({
  id: 'word-degenerate-line-spacing-single',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-DOC] §2.9.146',
  },
  description: 'Preserve a non-collapsing single-line fallback for exact or automatic line spacing at or below zero, consistent with the native LSPD representation.',
});

export const WORD_AUTO_MULTIPLE_BASELINE_PIN = defineCompatibilityRule({
  id: 'word-auto-multiple-baseline-pin',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'auto-multiple-baseline-pin',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'Paint a positive automatic line-spacing multiplier with its glyph baseline pinned inside the single design line, placing extra leading or compressed overflow toward block-end; this is draw-only and does not replace the centered trailing-mark pagination metric.',
});

export const WORD_MIXED_ANCHOR_VISIBLE_LINE_METRICS = defineCompatibilityRule({
  id: 'word-mixed-anchor-visible-line-metrics',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/anchor-host-metrics.test.ts#reserves host line height without using its zero-ink box for a visible run baseline',
  },
  description: 'In LibreOffice line boxes a zero-ink drawing anchor host reserves its line and grid height while visible neighboring glyphs retain their own ascent, descent, and design-line baseline. Library policy, no measurement: line metrics choice for mixed anchor and visible content (PR #1035). In Word\'s line boxes the anchor adds nothing beside visible content (WORD_ANCHOR_LINE_HEIGHT).',
});

export const WORD_JUSTIFICATION_LEADING_INDENT_EXCLUSION = defineCompatibilityRule({
  id: 'word-justification-leading-indent-exclusion',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/text-distribute.test.ts#forwards (segs, slack, firstContentSi, lastDrawnSi) positionally',
  },
  description: 'Keep leading whitespace used as a first-line text indent fixed while distributing justified-line slack across content in a left-to-right line. Library policy, no Office measurement: kept the existing behaviour in PR #483; nothing measured.',
});

export const WORD_COLLAPSIBLE_LINE_EDGE_VISIBLE_FIT = defineCompatibilityRule({
  id: 'word-collapsible-line-edge-visible-fit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'visible-prefix-fit-sweep',
    application: 'Microsoft Word',
    version: '16.0.20430',
    platform: 'Windows',
  },
  description: 'Library fitting uses the visible prefix, excluding a collapsible U+0020 edge separator. ST_Jc (§17.18.44) defines inter-word justification, not an edge-space admission charge. Word mode-14 mixed-format Latin output retains a naturally fitting prefix when only its edge separator exceeds the band; mode-15 compression controls use the same visible prefix. Canonical joining must not turn formatting-only source seams into different admission decisions. This replaces an unsupported separator-charge policy, without adding compression to older modes. Right-to-left lines fit by their visible prefix as well (WORD_RTL_LINE_END_SPACE_HANGS); line planning keeps their visible text inside the band, the line-end spaces standing outside it. Other glyphs and authored fixed-width/atomic units retain their existing fit contracts. Evidence: Word compatibility-mode 14 output in PR #1703, and the #1896 Windows sweep (Arial 10pt, a bold run before the line-end space): a line keeps its last word at 110.25pt and not at 110.0pt, the 110.06pt visible prefix, in mode 14 and in a mode-15 left-aligned line.',
});

export const WORD_LINE_END_SPACE_HANGS = defineCompatibilityRule({
  id: 'word-line-end-space-hangs',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'justify-1934',
    application: 'Microsoft Word',
    version: '16.0.20527.20088',
    platform: 'Windows',
  },
  description: 'The U+0020 and U+3000 spaces that end a left-to-right line (soft-wrapped, ended by a manual break, or paragraph-final) hang past it: they take no part in justification or in centre/right alignment, and Word paints no underline, double underline, strike-through, double strike-through, highlight or shading over them; with ulTrailSpace (§17.15.3.8) the hanging spaces keep all of these, clipped at the right edge of the band of the line (decorated wrapped and paragraph-final U+0020/U+3000 tails, both orders, space-only runs; right, centre and justified lines; with and without a linesAndChars grid, which changes nothing). Windows Word controls in compatibility modes unset, 11, 12, 14 and 15 (Times New Roman 12pt and Arial 11pt, plain, bold and larger runs, one or three trailing spaces, ideographic-space separators, a tab earlier on the line, spaces in their own decorated runs, a text box) end every justified line flush at the right margin (both, distribute, lowKashida and highKashida within 0.6pt; mediumKashida and thaiDistribute lines also end flush but Word breaks those Latin controls at other words, a separate line-breaking difference) and place centre/right-aligned lines by their visible text, wrapped, break-ended and final alike (one, three and ideographic trailing spaces before a break: right +3.2/+9.2/+12.1pt, centre half that, before this rule). Mode-15 justified lines fit their visible width (WORD_JUSTIFIED_INTERWORD_COMPRESSION), which drops line-end U+0020 and U+3000 alike: a line-end U+3000 that overflows the margin hangs and the visible text ends flush (blk-0898-u3000-mode15: Latin words with U+3000 separators 538.6pt against Word 538.5pt, CJK lines after Latin prefixes within 1.5pt; before, 11-12pt short); the whole U+0020/U+3000 tail hangs and the U+0020 gaps opening into it take no slack, while wordWrap-off paragraphs and lines with right-to-left text keep their U+3000 in the visible width. Paragraphs with wordWrap off (§17.3.1.45) keep every trailing space in the line, measured for U+0020, three U+0020 and U+3000 on right and centre lines, bordered or not, Latin and CJK, in modes unset and 15 (right: 3.0, 9.0, 12.0pt short of the margin). Right-to-left lines and other white space characters (NBSP, tab) keep their previous geometry. A snapToChars grid changes nothing here either. Without ulTrailSpace 3 to 140 underlined U+0020 at the end of a line, reaching past it or not, before text and at the paragraph end, have no underline, strike-through or shading; with it, as Japanese templates write it, the decoration covers them, U+3000 alike, to their end or to the edge of the band, whichever comes first (Windows Word controls, 72 cases without and 96 with ulTrailSpace in each of modes 14 and 15: no grid, linesAndChars, snapToChars and snapToChars in vertical text, in the body and in a table cell).',
});

export const WORD_LINE_END_JUSTIFICATION = defineCompatibilityRule({
  id: 'word-line-end-justification',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898',
    application: 'Microsoft Word',
    version: '16.0.20527.20088',
    platform: 'Windows',
  },
  description: 'How a justified paragraph (§17.18.44) justifies a line that does not end at a soft wrap. A line ended by a manual break (§17.3.3.1 br textWrapping, also clear=all, and cr) is justified like a soft-wrapped line unless doNotExpandShiftReturn (§17.15.3.5) is set; a single word stays at its natural width; under lowKashida, mediumKashida, highKashida and, before mode 15, thaiDistribute a space-free (CJK) line stays ragged. A line ended by a page or column break is justified like a soft-wrapped line before compatibility mode 15 and like a final line from mode 15, whatever doNotExpandShiftReturn says. Final lines stay unjustified, except distribute: before mode 15 (mode unset, 11, 12, 14) its final, break-ended and page/column-break-ended lines are spread by an equal advance after every grapheme cluster but the last, spaces included (fit residual 0.1-0.2pt), with hanging line-end spaces outside, and with an East Asian default font after the first two steps of WORD_JUSTIFIED_STRETCH_ORDER, and one character by itself is centred (Windows PDFs of seven mode 14 documents with a 36pt digit in a distributed paragraph of 289pt or a little less; not measured, and left at the start: a fitText region of several characters, a word of combining marks, a character behind U+3000 and one behind a list label; LibreOffice leaves one character at the start, so a model laid out as it does too); from mode 15 so are those with a gap between words or characters, and a Latin single word is centred. From mode 15 a thaiDistribute line ended by a manual break is spread per character too, single words included. Only gaps after the last tab are justified on these lines (kashida and automatic East Asian spacing included), and a line with a tab is not centred (unmeasured). Right-to-left lines keep word justification. Existing mode-15 Word controls with unmarked Hebrew runs and a manual break spread ordinary source-space gaps flush across the band. Validated acquired source-space cells preserve those opportunities and their original run scopes; the prior segment-seam restriction was a library representation limitation, not a Word rule closing these spaces. Unsupported character-style, mixed-visible, terminal-budget and rewrite geometry keeps the original parent view and its alignment limits; a compressed mode-15 line keeps the opportunities its fit used. Fixed-pitch cells (fitText, character grid) stay whole in the character spread, and hanging ones take no part in it; one fitText region (§17.3.2.14) split over several runs stays whole, and so does a grapheme cluster continuing across a formatting seam (UAX #29 over the contiguous text: combining marks, regional-indicator pairs, emoji ZWJ sequences), while a seam that only forbids a line break still opens a gap. doNotExpandShiftReturn does not affect distribute (blk-0898-brk-nexp controls). Synthetic Windows Word controls blk-0898-brk-* and -hard-* in modes unset, 11, 12, 14 and 15, with and without doNotExpandShiftReturn, for both, distribute, low/medium/highKashida and thaiDistribute: Latin multi-word, single-word, CJK, mixed, tab, RTL Hebrew, zero-margin table cell, br clear=all, cr, break at the paragraph end, column and page breaks. All lines but mixed Latin/CJK lines match per character within 2.4pt.',
});

export const WORD_JUSTIFIED_STRETCH_ORDER = defineCompatibilityRule({
  id: 'word-justified-stretch-order',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'justified-stretch-order-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.18.44 lets both widen the spacing between words and distribute the pitch of every character too, without saying which gap gives way first. Word fills a line in three steps. (1) Every U+0020 up to a width of its own: in compatibility mode 15 one and a half times its advance, all in proportion; before it (mode 14, 12 and none) the average character width of its face, twice the floor of WORD_LATIN_INTERWORD_XAVG_FLOOR, plus half the character spacing or grid delta it carries, the space with the most room first until all have the same room left. Without an East Asian default font (below) this step is left out before mode 15: all spaces widen alike. The half cells of WORD_BALANCED_SPACE_CELL take no part. (2) The gaps of WORD_EAST_ASIAN_AUTO_SPACE up to twice their natural width, shared in the same two ways. (3) The rest in equal parts to every space, every automatic gap and every boundary beside an East Asian character or mark. The boundary between such a character and a space after it counts as well, so a space between two ideographs takes two parts, and so does U+3000 between any two characters. distribute has the same first two steps and gives one part of the third to every character but the last, Latin letters included, on soft-wrapped, break-ended and final lines. Hangul opens no boundary under both, and where the document\'s default East Asian language is Korean only the U+0020 and the automatic gaps widen. The default East Asian font is that of w:docDefaults (§17.7.5.1), and it is an East Asian font if the reference names the East Asian slot of the theme (§17.18.96), or its entry in the font table records Far East code pages (§17.8.3.20 csb0) or, without them, such a character set (§17.8.3.2), or, without either, its name is written in an East Asian script. Without one distribute gives letters no part (it still opens the boundaries of Hangul), its final and break-ended lines keep the equal advance of WORD_LINE_END_JUSTIFICATION, and in mode 15 a space between two ideographs takes one part and U+3000 one part beside an East Asian character and none between others. From mode 15 on the lines of the other types with automatic gaps are filled like this too: thaiDistribute in all three steps, the kashida types without the second; before it their automatic gaps keep the natural width. Evidence: Windows Word 16.0.20625, a Japanese installation, 20 documents with 8520 paragraphs (modes 15, 14, 12 and none; doNotCompress and compressPunctuation; balanceSingleByteDoubleByteWidth; linesAndChars charSpace 4096 and -1161; ja-JP, zh-CN, ko-KR, no language and no styles part), first lines stretched by 2 to 55pt; two of them, modes 15 and 14, exported again by an English installation, where no glyph moves by more than 0.12pt. These 20 name a Japanese default font, except the one without a styles part (mode 15), which is the evidence for mode 15 without such a font; a document with a styles part and a Latin default font was not measured in mode 15. The equal shares before mode 15 come from four documents with a Latin default font exported by the English installation, whose lines with two faces add the same to every space within 0.1pt. The Japanese installation widens by face there too: controls without a styles part in modes 14, 12, 11 and none take the first step, and their distribute letters a part of the rest. The English installation is followed, as a document with a Latin default font is more likely to be its own. The rule gives every gap of a line within 0.3pt in 405 of 429 both lines and 281 of 298 distribute lines of mode 15, and in 420 and 291 of them in mode 14; most of the rest are within 0.6pt. Not followed: a space beside an inline picture, which takes no part in the first step; U+00A0, which widens like a space before mode 15; Han and marks set in a Korean face, which behave like Hangul; under the Thai and kashida types the ideographs of a mode 15 thaiDistribute line, which take a part in Word once the line holds a space or an automatic gap, the first step of lines without an automatic gap, and the automatic gaps of kashida lines before mode 15, which Word leaves out. No snapToChars line is stretched.',
});

/** Widest a U+0020 of `advancePt` grows in compatibility mode 15 before any
 * other gap does ({@link WORD_JUSTIFIED_STRETCH_ORDER}). */
export function wordMode15JustifiedSpaceMaximumPt(advancePt: number): number {
  return advancePt * 1.5;
}

/** The same before mode 15: the whole of what the space may keep half of
 * ({@link WORD_LATIN_INTERWORD_XAVG_FLOOR}), and half of the pitch added to it. */
export function wordEarlierJustifiedSpaceMaximumPt(floorPt: number, addedPitchPt: number): number {
  return floorPt * 2 + addedPitchPt / 2;
}

/** The justified paragraphs whose spaces {@link WORD_JUSTIFIED_STRETCH_ORDER}
 * widens up to a width that depends on their face. */
export function wordJustifiedSpaceMaximumNeedsFace(
  compat: Readonly<{ lineEndJustificationBeforeMode15: boolean; eastAsianDefaultFont: boolean }>,
  alignment: string | undefined,
): boolean {
  return compat.lineEndJustificationBeforeMode15 && compat.eastAsianDefaultFont
    && (alignment === 'both' || alignment === 'justify' || alignment === 'distribute');
}

export const WORD_KASHIDA_LINE_FIT = defineCompatibilityRule({
  id: 'word-kashida-line-fit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898-kfit',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'Line fit and soft-line justification of the kashida and Thai justification types (§17.18.44). A mediumKashida line takes the next word only while its natural width (hanging line-end spaces excluded) stays within its available width less a 10% reserve, and a highKashida line less a 20% reserve; lowKashida, both, distribute and thaiDistribute fit the whole width. From compatibility mode 15 the reserve is that share of the line\'s own width, so the line fits into 0.9 / 0.8 of the width between its indents, the first line after its first-line or hanging offset. In modes unset, 11, 12 and 14 (identical in every control) the reserve is that share of the width from the line\'s start edge (the paragraph\'s start indent, w:left / w:start in either direction, or a float edge narrowing that side; first-line and hanging offsets do not count) to its far edge (a float edge narrowing that side, else the column or table cell edge past the trailing indent), taken from the line\'s own width: a trailing indent and a first-line indent do not shrink it. An aligned (right) tab cell takes no reserve: it may reach its stop anywhere in the band, while the text before the tab keeps the reduced fit width. The reserve narrows the fit width of the line breaker only, the force-break of an over-wide word or CJK run included; paint still justifies every soft-wrapped line to the full width, so the reserve is spent by stretching. A soft-wrapped lowKashida, mediumKashida, highKashida or thaiDistribute line opens no inter-CJK gaps: its slack goes to its spaces, and a space-free CJK line keeps its natural width at the line start (both and distribute still spread CJK). Evidence: synthetic Windows Word 16.0.20527 controls blk-0898-kfit-mode{none,14,15} (K1-K6 Latin with short and long words, double spaces, Arial 10pt and Times New Roman 20pt; K7 MS Mincho CJK; K8 Tahoma Thai; full 481.9pt width), blk-0898-longword-mode{none,15}, blk-0898-kfitn-mode{none,15} (Times New Roman 12pt and Arial 10pt at full width, a 113.4pt right indent, 141.75pt indents on both sides and a 300pt right indent) and blk-0898-kfit5-mode{none,11,12,14,15} (right, both-side and left-only indents, a 70.9pt first-line indent, a 70.9pt hanging indent, left/right indents with a first-line indent, a 300pt cell of a table indented 50pt, and right-to-left Arabic paragraphs with no indent, a w:right and a w:left indent) and blk-0898-kfit6-mode{none,14,15} (Latin and Arabic bidi paragraphs, Arabic in left-to-right paragraphs, no / end / start indent) and blk-0898-kfit7-mode{none,15} (a tbRl section, vert and eaVert text boxes, 300pt cells with 5.4pt and 20pt margins and a first-line indent, 150pt square-wrapped floats at either column edge, right tabs, Thai). Admissible fit widths at full width are [0.89909, 0.90179) and [0.79931, 0.80018) of 481.9pt in every mode. Before mode 15, for example: right indent 113.4pt medium [320.2, 322.4) against 320.3; left indent 113.4pt high [283.6, 301.9) against 294.8; both-side indents high [129.6, 130.6) against 130.4; hanging indent medium first line [426.5, 441.5) against 440.8 and later lines [367.9, 388.9) against 369.9; first-line indent medium first line [336.2, 367.9) against 362.8. In mode 15: right indent 113.4pt high [286.9, 301.9) against 294.8; first-line indent medium first line [367.9, 406.2) against 369.9; both-side indents high [155.7, 159.0) against 158.7; the cell high [237.3, 242.2) against 240 in every mode. Cells with margins in mode 15: 0.9 / 0.8 of the cell text width (5.4pt margins: medium [258.9, 265.9) against 260.3, high [224.6, 235.9) against 231.4; 20pt margins: high [208.0, 208.9) against 208.0), and the first-line indent in a cell likewise. Float-narrowed lines (a 322.9pt window), in both modes: medium [289.2, 294.9) against 290.6 and high [251.3, 265.9) against 258.3, where a reserve of the column (274.7, 226.5) is contradicted. Right tabs: a highKashida cell ending at 425pt (past the 385.5pt fit) and a mediumKashida cell ending at the margin stay on their lines, while highKashida text before a margin tab wraps at the fit width. Vertical text: the tbRl Latin lines (728.5pt) and the mode-15 CJK lines break as horizontal lines of that length do. A fixed fraction of the indented width before mode 15, a reserve of the column for a float-narrowed line, a constant amount, or a reserve per space, character or em is contradicted. The renderer reproduces every Latin, CJK and Thai medium/high paragraph of these controls line for line except the mode-unset K7 CJK paragraphs, and K7 mixed label+CJK lines put all slack into the space, within 1.7pt per character. The kfit5 cell matches once its geometry matches Word: without a styles part Word gives that cell no left/right margins while the renderer applies 5.4pt (a separate table-geometry difference). Right-to-left paragraphs take w:left / w:start as the start indent and fit by their visible prefix (WORD_RTL_LINE_END_SPACE_HANGS); with it every kfit5 Arabic paragraph matches before mode 15, while in mode 15 the R0 paragraphs carry a separate Arabic measurement difference. The renderer reproduces the kfit7 tbRl Latin paragraphs, mode-15 tbRl CJK paragraphs, cells in mode 15, the right-floated paragraphs, the vert text box mediumKashida paragraph, the right tabs not beside a float, and the spaced Thai paragraphs line for line (Thai base characters within 0.4pt after the label line under both and the kashida types; thaiDistribute and final distribute lines keep their separate spreading differences). Differences there that are not this rule: before mode 15 Word sets cell text at another position and width than mode 15 (both included); vertical text boxes are laid out with a longer line than the renderer gives them (a one-character difference in both, a one-word difference in highKashida); a right tab beside a float, the label line of a Thai paragraph, a long Thai chunk and the pagination of the left-floated paragraph differ for every justification type. Left and leading tabs (blk-0898-kfit8-mode{none,15}: left stops at 72, 216 and 360pt after a label and before the text, both/medium/highKashida) keep the fit width for the text after the stop and match Word line for line within 0.6pt, except the highKashida label line with the 360pt stop, where Word carries the tab to the next line with its first word and breaks that word inside (a tab-wrap behaviour not reproduced). Right-to-left start stops differ for every justification type, both included (the renderer shrinks the last start-stop gap as its cell fills the line, where Word keeps the gap at the stop and wraps), a separate right-to-left tab difference. A float edge on the far side close to the band edge (blk-0898-kfit9-mode{none,14}: Courier New, a 57pt right indent, medium and high, the float edge 1-10pt inside the band edge) still ends the reserve base: every first line beside it holds the word whose end lies between the float-edge fit and the fit of the band edge less the trailing indent, as this rule gives. The renderer admits those lines by this rule; its float search after a rejected head unit asks the unchanged float solver on the real band for the smaller of the interior and far-edge widths, taking a window that holds its own kind\'s width, else steps on the line grid up to where the larger width is found; past 32 such steps on one line it takes the window of the larger width (library policy for an unmeasured geometry: a long run of far-edge windows that each fail their own width). Before mode 15 any negative trailing indent removes the reserve: the line fits its whole width (blk-0898-floats-negind-mode{none,11,12,14,15}: a 100-character Courier New word force-broken at the fit, medium and high, start indents 0, 176.35 and 300pt each also 3.6pt further in, trailing indents -5 to -56.7pt: all 76 first lines in modes unset, 11, 12 and 14 hold floor(W / advance) characters, where a reserve of the width to the column edge (the rule for a non-negative trailing indent, which the same controls confirm at 0 and +40pt in 24 of 24 lines), of the line\'s own width or of the width to the page edge is contradicted in every line; mode 15 keeps its reserve of the line\'s own width in all 76; a float 1pt past the band edge and word-fit lines change nothing; kfit9, -40pt: a highKashida line of a 345.5pt window holds 316.9pt). Past the page edge (-80 and -120pt) Word ends the line about 5.6pt past the page edge for every justification type, both included, a separate negative-indent limit the renderer does not apply. Unmeasured: centre tab cells under a reserve and first-line indents beside a float. Unresolved (blk-0898-floats-strip, issue #2059: a left float makes the far-edge window too narrow for its reserve, a right float edge 1/4 or 3/4 of the far-edge strip inside the band follows on the next line): in mode 15 every line matches; before mode 15 a paragraph that is the first on its page, with a tight left float, sets the word below that float rather than in the strip window this rule admits (by 1.4pt medium, 2.9pt high), while a square left float breaks it on its first line, and the other paragraphs show the separate pre-15 behaviour of a paragraph anchoring its own floats; the renderer keeps its search there. Unreproduced: in mode unset Word sets the Latin label of a low/medium/highKashida CJK paragraph alone on its first line and breaks the CJK run without kinsoku; lowKashida and thaiDistribute CJK lines push a line-end U+3002 to the next line where the renderer hangs it. Thai cluster spreading of thaiDistribute, kashida elongation of Arabic words, East Asian automatic spacing on these lines and the mode-15 interword compression of both, distribute, lowKashida and thaiDistribute lines keep their separate models.',
});

/** Line-fit policy of {@link WORD_KASHIDA_LINE_FIT}: a line's text may fill
 * `fraction` of its available width, less `reserveShare` of the width from the
 * line's start edge to its far edge (the float edge on a narrowed side, else
 * the column or cell edge past the trailing indent); undefined keeps the whole
 * width. */
export function wordJustifiedLineFit(
  alignment: string | null | undefined,
  compat: Pick<DocxCompatProfile, 'kashidaLineFitMode15'>,
  baseRtl: boolean,
  wordWrap: boolean,
  trailingIndentPt = 0,
): { readonly fraction: number; readonly reserveShare: number; readonly rtlVisiblePrefix: boolean } | undefined {
  // Before mode 15 a negative trailing indent, from -5pt, removes the reserve
  // (blk-0898-floats-negind: 76 of 76 lines; blk-0898-kfit9).
  const reserve = !compat.kashidaLineFitMode15 && trailingIndentPt < 0 ? 0
    : alignment === 'mediumKashida' ? 0.1 : alignment === 'highKashida' ? 0.2 : 0;
  const rtlVisiblePrefix = wordRtlLineEndSpaceHangs(baseRtl, wordWrap);
  if (reserve === 0 && !rtlVisiblePrefix) return undefined;
  // From mode 15 the reserve is a share of the line's own width; before it, a
  // share of the width from the start edge to the far edge.
  return compat.kashidaLineFitMode15
    ? { fraction: 1 - reserve, reserveShare: 0, rtlVisiblePrefix }
    : { fraction: 1, reserveShare: reserve, rtlVisiblePrefix };
}

/** Observed Word 16.0.20527 compatibility, not an ECMA separator-charge rule.
 * Paragraph bidi (§17.3.1.6) and resolved run rtl/cs (§17.3.2.30/7) are distinct.
 * Mode15 homogeneous Arabic-bearing runs (including a same-run Latin label)
 * in baseRTL medium/highKashida charge the actual soft-edge U+0020. Sole-run
 * rtl=true countercontrols keep visible fitting; absent and explicit false
 * agree. Medium-line separator6/8/8.5/12pt controls cross the existing fit
 * band at the full measured advance. Both reserves remain unchanged.
 * Arial12 establishes the class; face names are not admission predicates.
 * Thirty source-bound accepted/next boundaries across three indent classes
 * agree. Non-Arabic counterexamples require the Arabic-bearing gate. Other
 * modes, mixed formatting/directions, fields/tabs/generated content and
 * vertical contexts retain their existing policy. This never changes final
 * line hanging or paint, and never remeasures source substrings. */
export function wordUnmarkedArabicKashidaChargesSourceSpace(
  paragraph: ParagraphLayoutSource,
  compat: Pick<DocxCompatProfile, 'kashidaLineFitMode15'>,
  baseRtl: boolean,
  wordWrap: boolean,
  horizontal: boolean,
): boolean {
  if (!compat.kashidaLineFitMode15 || !baseRtl || !wordWrap
    || (paragraph.alignment !== 'mediumKashida' && paragraph.alignment !== 'highKashida')
    || !horizontal
    || (paragraph.numbering !== null && paragraph.numbering !== undefined)
    || paragraph.runs.length !== 1 || paragraph.complexFieldBoundaries !== undefined) return false;
  const run = paragraph.runs[0]!;
  if (run.type !== 'text' || run.rtl === true || run.cs === true
    || run.ruby || ('rubyBaseContinuation' in run && run.rubyBaseContinuation) || run.noteRef || run.fitTextVal !== undefined
    || ('optionalHyphen' in run && run.optionalHyphen)
    || ('noteSeparatorCharacter' in run && run.noteSeparatorCharacter)
    || /[\t\r\n\u00ad\ufffc]/u.test(run.text)) return false;
  return /(?=\p{Script=Arabic})\p{Letter}/u.test(run.text);
}

export const WORD_RTL_LINE_END_SPACE_HANGS = defineCompatibilityRule({
  id: 'word-rtl-line-end-space-hangs',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898-bidi-fit',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'A right-to-left paragraph (§17.3.1.6 bidi) with wordWrap on (§17.3.1.45; with it off nothing hangs and the space is charged) fits each line by its visible prefix under every alignment and compatibility mode: the U+0020 that ends the line does not count against the width, as on left-to-right lines (WORD_COLLAPSIBLE_LINE_EDGE_VISIBLE_FIT), replacing the library policy that charged it on right-to-left lines. The space then hangs: a justified line spreads its slack over the visible text, which fills the band, and the space stands outside it on the side it is drawn (left of right-to-left text; right of a Latin run drawn rightmost, past the start edge). A soft-wrapped line that is not justified hangs it whole too: the visible text stands at the margin it is aligned to, or is centred alone. The space is part of the line, justified or not, and hangs only as far as it does not fit, where its run runs against the paragraph and follows a run of the other direction, or where, before mode 15, a run without w:rtl holds it and the right-to-left text it follows; the first holds in left-to-right paragraphs as well (rtl-line-end-r13, modes 14 and 15, both paragraph directions, left, centre, right and both; blk-0898-bidi-order agrees). A last line, a line ended by a break and a lowKashida line keep the space inside the band while it fits there and otherwise start at the band; line-end spaces split across runs are resolved run by run, each hanging only when nothing but other line-end spaces lies between it and the line\'s edge on its drawn side; a space drawn between segments cannot hang, so any overflow it leaves is absorbed into it and no visible glyph leaves the band (library policy for cases no control measured). Measured (#2075): Windows Word 16.0.20527 synthetic controls blk-0898-bidi-fit-{arial,tnr}-mode{14,15} and blk-0898-bidi-fitctl-mode{14,15} (Arabic, Hebrew and Latin bidi paragraphs, left, start, centre, right, both, distribute, low/medium/highKashida, no indent and a start indent, swept over fit widths): with the visible fit the renderer breaks 135 more of their 3676 labelled paragraphs as Word does and none fewer (left, distribute and lowKashida gain; every Arial mode-14 paragraph matches), and left-aligned lines start within 0.3pt of Word. Earlier evidence for the justified types: blk-0898-kfit6-mode{none,14,15} and blk-0898-kfit5 (Latin and Arabic bidi paragraphs, both / mediumKashida / highKashida, start and end indents) match Word only with the visible fit; the WORD_KASHIDA_LINE_FIT reserve applies on top, taking w:left / w:start as the start indent. The source-owned mode-15 rule wordUnmarkedArabicKashidaChargesSourceSpace supersedes visible admission only for its homogeneous unmarked Arabic-bearing baseRTL medium/high class. On an unjustified line holding a tab, a line-end space that the visual order of line planning draws inside the line (for example the space of a left-to-right run after the tab) is charged (controls-1672 tabs-content-fitting-r4 rtl Latin rows after a leading tab: Word sets 12 words where the visible fit would admit 13; the charge restores those 12-word lines). Elsewhere an interior line-end space keeps the library policy for cases no control measured: the line is admitted by its visible width and the overflow is absorbed into that space. Separate differences that remain: Word sets lowKashida lines with partial spreading (kashida elongation is not modelled, so the renderer spreads spaces over the band), and mode-15 interword compression of right-to-left justified lines stays outside WORD_JUSTIFIED_INTERWORD_COMPRESSION.',
});

export const WORD_MODE15_MIXED_DIRECTION_FINAL_SPACE = defineCompatibilityRule({
  id: 'word-mode15-mixed-direction-final-space',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'w2041-final',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'From compatibility mode 15, the U+0020 that ends a paragraph counts against the line width when its run direction (w:rtl, §17.3.2.30) differs from the paragraph direction (§17.3.1.6 bidi): a bidi paragraph ending in a run without w:rtl, or a left-to-right paragraph ending in a w:rtl run. Every other paragraph-final and line-end space keeps its visible-prefix fit (WORD_COLLAPSIBLE_LINE_EDGE_VISIBLE_FIT, WORD_RTL_LINE_END_SPACE_HANGS). Measured (#2041) with Windows Word 16.0.20527 synthetic controls w2041-final-mode{none,14,15}: single-line Arial 12pt paragraphs of Latin and Hebrew words, with and without a final space, in bidi and left-to-right paragraphs with and without w:rtl runs, the band swept in 0.5pt steps across the final space: only mode 15 with mismatched directions wraps the last word until the band holds the space (13 steps against 6 or 7 for every other combination), the same for Latin and Hebrew. blk-0898-bidi-fit and bidi-fitctl mode-15 paragraphs confirm it for left, start, centre, right, end and lowKashida (15 more paragraphs break as Word does, none fewer). Justified both, distribute and thaiDistribute lines, which mode 15 can compress, and the reserved medium/highKashida types keep the visible fit there.',
});

/** Scope of {@link WORD_RTL_LINE_END_SPACE_HANGS}: right-to-left paragraphs
 * whose line-end spaces can hang (wordWrap on, §17.3.1.45), under every
 * alignment. The single gate of fitting and line planning. */
export function wordRtlLineEndSpaceHangs(baseRtl: boolean, wordWrap: boolean): boolean {
  return baseRtl && wordWrap;
}

/** Whether a soft-wrapped justified line opens no inter-CJK gaps, so a
 * space-free CJK line keeps its natural width ({@link WORD_KASHIDA_LINE_FIT}). */
export function wordSoftLineJustifiesAtSpacesOnly(alignment: string | null | undefined): boolean {
  return alignment === 'lowKashida' || alignment === 'mediumKashida'
    || alignment === 'highKashida' || alignment === 'thaiDistribute';
}

/** Scope of {@link WORD_LINE_END_SPACE_HANGS}. */
export function wordLineEndSpaceHangs(bidi: boolean, wordWrap: boolean): boolean {
  return !bidi && wordWrap;
}

/** Visible-prefix projection of {@link WORD_COLLAPSIBLE_LINE_EDGE_VISIBLE_FIT}. */
export function wordVisiblePrefixFitWidthPx(
  widthPx: number,
  trailingSpacePx: number,
  baseRtl: boolean,
): number {
  return widthPx - (baseRtl ? 0 : trailingSpacePx);
}

export const WORD_JUSTIFIED_INTERWORD_COMPRESSION = defineCompatibilityRule({
  id: 'word-justified-interword-compression',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'linefit-justified-interword-compression-matrix',
    application: 'Microsoft Word',
    version: '16.113',
    platform: 'macOS 27.0',
  },
  description: 'Word 16.113 mode-15 both/justify LTR horizontal bounded lines fit by their visible width. A U+0020 run supplies gaps only when its nearest non-space cells on both sides are text glyphs; every standalone consecutive space counts, NBSP does not. Grapheme clusters are atomic: a space with a combining extension remains fixed, including source seams. Tabs, inline objects, ruby, fixed-width fitText cells and line edges keep adjacent spaces fixed, and nothing before the last tab of a line counts: the text after it stands on its stop (Windows Word 16.0, 192 lines of Courier New with none or three U+0020 before a tab and with no tab, C in 0.25pt steps: all end alike with a tab, as after a head without spaces). The unmeasured fitText interaction preserves its existing fixed pitch and atomic wrapping (§17.3.2.14). Run face, size, fields, note references, symbol glyphs, soft/no-break hyphens and zero-width text do not gate eligibility. WORD_EAST_ASIAN_AUTO_SPACE gaps between text cells join this family with their natural width. With overflow C and natural opportunity sum S, accept C <= S/4 and C/(S + candidate line-end space width) <= 0.5 * E/Sprime, where E is the expansion without the candidate and Sprime includes that alternative line-end space. Fit, retained paint and justification use the breaker advances; kerning follows WORD_KERN_THRESHOLD_AUTHORITY. Paint allocates the accepted overflow proportionally: delta_i = -C*w_i/S; final lines receive it too. A line with room to spare follows WORD_JUSTIFIED_STRETCH_ORDER instead; sparse contextual space acquisition avoids shaping full overlong words during candidate fitting. Evidence: 240 Word controls bracket zero/one/many gaps, repeated spaces, separator runs, NBSP, mixed sizes/faces, fields, notes, symbols, hyphens, tabs, first indents, drop caps, floats, final lines, ruby and one/two inline objects of 0.5/1/2 em. Mixed-width second-boundary brackets agree. Independent 734- and 382-probe remeasurements preserve all uniform arithmetic verdicts; these overlapping sets substitute for the unavailable historical 758-set. Normative ST_Jc (§17.18.44) specifies inter-word justification, not this observed arithmetic. The final positive-threshold sweep agrees on 63/66 admissions and all 68 kerning-switch observations. Three Times New Roman admissions remain mismatches: K1-tnr-ot0-3, K1-tnr-ot1-2 and K1-tnr-ot1-3. Native Canvas measures both the complete source and its segmented prefix at 205.83984375pt, while the pinned-font HarfBuzz authority measures 204.5390625pt; no source-seam correction or empirical amount bridges that native shaping difference. A matched K1-tnr-ot0-2/K1-tnr-ot1-2 pair at 201.45pt has identical measured inputs (C=4.38984375pt, S=13.5pt, E=57.1248046875pt, Sprime=13.5pt, separator=4.5pt), yet Word rejects flag-off and accepts flag-on. The quarter bound rejects both in the library: flag-on remains a known mismatch. Together with corpus paragraph [213], PDF lines 376/377, and paragraph [843], PDF lines 1433/1434 (four lines), and the earlier flag-dependent observation, this is an accepted unresolved Word predicate, not evidence for a flag guard or a fitted coefficient; a 44-control investigation did not establish a general suppression rule (15/44 decision-balance and 30/44 grid-guard disagreements). Corpus paragraph [577], PDF lines 966/967, is left-aligned mode 14: the existing OpenType gate disables space fitting after the kerning correction. This accepted separate-mode limitation belongs to issue #1660/#1702 and its owner; this mode-15 rule does not extend into it. Font-table alternate-name/substitute-font selection differences are outside same-font fidelity acceptance. Direct letter seams and unequal typography remain shaping evidence gaps, with previous boundaries retained. Object/text origins also show a slack-independent export residual, which is not corrected with a fitted advance. The distribute/lowKashida extension has the bounded evidence recorded beside the admission gate below. On a linesAndChars grid Windows Word 16.0.20625 follows the same bounds: a line of twelve Times New Roman words of 12pt, made narrower by 0.25pt at a time, keeps its last word up to an overflow of 7pt with charSpace -1725 and of 8.5pt with 532, as the renderer does. Other alignments, modes, snapToChars grids, RTL/vertical and unbounded widths retain their previous policy. Windows Word (Microsoft 365, ExportAsFixedFormat) controls of a justified 16pt bold Times New Roman line at 470/467.8/467pt in mode 15, each exported with and without lineWrapLikeWord6 (six controls of the IEEE line-fit matrix), give identical line ends and identical compressed gaps in every pair, so that switch does not exclude a line from this rule; the renderer reproduces all six. A word that holds a break of its own (after a hyphen or a dash) is a candidate piece by piece: each piece is judged by the same terms against the line that ends with the piece before it, and the line keeps the pieces up to the first refused one (Windows Word 16.0.20625, Times New Roman 10pt, 13 spaces, overflow in 0.25pt steps: "built-in" stays whole to 8pt over, then "built-" stays until it is 8pt over itself; "CoV-2" alike). Where the gaps cannot take a word whose last mark may hang (§17.3.1.21), the word is judged without that mark by the same terms: then the mark hangs whole and the gaps take the rest. Windows controls of a Japanese installation (mode 15, 12pt Times New Roman, ten spaces, compressPunctuation and doNotCompress, with and without a linesAndChars grid, overflow in steps of 1pt) keep a word up to 6.6pt of overflow and up to 9.6pt with a `.` or `,` of 3pt, at the end of the paragraph too, every word within 0.3pt of its place here; of two earlier sets of 1,080 and 514 lines all end so, and 1,040 and 490 if the mark counts. Beside narrowed spaces the mark hangs only in the documents that WORD_LATIN_LINE_END_ROOM names. The renderer lets it hang in every document where the text before it fits at its natural width (§17.3.1.21), which an English installation is not measured for: so without such a font a line with one to three spaces keeps a word that ends with a mark of 3pt while the overflow is less than the mark, and a word without one up to 0.5 to 2pt, the room of the spaces. A piece before an optional hyphen (§17.3.3.29) behaves so in Word too and is left out: it stays only where it fits.',
});

/** Gate governed by {@link WORD_JUSTIFIED_INTERWORD_COMPRESSION}.
 * ECMA-376 §17.18.44 specifies justification classes, not this fit arithmetic.
 * Windows Word 16.0.20527 also admits the same near-overflow word under
 * distribute/lowKashida as under both: Courier New 12pt LTR start-tab final
 * cells and end-/center-tab wrapped cells in a 481.9pt band. All three classes
 * have identical first-line source glyph origins/advances; modes unset/14
 * instead move that word down. This bounded cross-alignment observation reuses
 * the existing proportional comparison and quarter-space cap, without claiming
 * that their thresholds were independently swept for the two new alignments.
 * The added alignments enable admission/contraction only; uncompressed
 * expansion retains its existing projection until bidi gaps have source-owned
 * physical edges. Paragraph acquisition additionally bounds the new alignments
 * to base-LTR content without strong RTL text or authored RTL marks; the scalar
 * gap model does not own mixed/RTL source edges. The new alignments also
 * never admit a unit or prefix with an internal CJK break opportunity by this
 * rule: the issue #1660 mode-15 distribute controls (BIZ UDGothic 8.5pt, 甲甲甲甲 +
 * 乙乙 + 丙丙丙丙 at 106.25-108.40pt) wrap the last ideograph where the cap would
 * admit it, as {@link WORD_MODE15_JUSTIFIED_SHARES} explains. Existing both/justify
 * behavior and the grid, width and shaping exclusions remain unchanged.
 */
export function wordJustifiedInterwordCompressionApplies(
  alignment: string | null | undefined,
  compat: Pick<DocxCompatProfile, 'justifiedInterwordCompression'>,
): boolean {
  return (alignment === 'both' || alignment === 'justify'
    || alignment === 'distribute' || alignment === 'lowKashida')
    && compat.justifiedInterwordCompression;
}

/** The existing quarter-space cap, shared with conservative refusal proofs.
 * An upper bound on S can certify refusal only; it cannot admit a line. */
export function wordJustifiedCompressionExceedsCap(overflow: number, naturalGapSum: number): boolean {
  return overflow > naturalGapSum / 4;
}

/** Observed proportional comparison. All lengths share one unit. Line-end
 * separators participate in the comparison but never receive paint slack. */
export function wordJustifiedInterwordCompressionFactor(input: Readonly<{
  overflow: number;
  naturalGapSum: number;
  candidateLineEndSeparator: number;
  previousOpportunitySum: number;
  expansionWithoutCandidate: number;
}>): number | undefined {
  const { overflow: C, naturalGapSum: S, previousOpportunitySum: Sprime,
    expansionWithoutCandidate: E, candidateLineEndSeparator: t } = input;
  if (!(C > 0) || !(S > 0) || !(Sprime > 0) || wordJustifiedCompressionExceedsCap(C, S)) return undefined;
  return C / (S + t) <= 0.5 * E / Sprime ? C / S : undefined;
}

export const WORD_OVERFLOW_PUNCTUATION_LANGUAGE_SETS = defineCompatibilityRule({
  id: 'word-overflow-punctuation-language-sets',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OE376] §2.1.56',
  },
  description: 'Apply the language-specific punctuation sets documented for Word in [MS-OE376] §2.1.56 to Chinese, Japanese, and Korean language runs, and let overflowPunct override kinsoku when both rules affect the same character. When an effective East Asian language is absent, content that actually selects the East Asian script path retains the union as a bounded fallback.',
});

export const WORD_LATIN_LINE_END_ROOM = defineCompatibilityRule({
  id: 'word-latin-line-end-room',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'latin-line-end-default-font-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Before compatibility mode 15 a Latin line takes a word that crosses its end in two ways: its spaces give way (WORD_LATIN_INTERWORD_XAVG_FLOOR), and a final `.` or `,` extends past the text limit (word-overflow-punctuation-latin-parent-run). An English installation of Word does both only in a document whose default East Asian font is an East Asian font, as WORD_JUSTIFIED_STRETCH_ORDER defines it. In any other document its lines break where their natural width ends, the mark included, in every alignment. A Japanese installation does both in every document. In mode 15 the same condition decides whether the mark of a word hangs on a justified line whose spaces take the rest (WORD_JUSTIFIED_INTERWORD_COMPRESSION): two documents without such a font, exported by both, keep the word on four lines each in Japanese and move it down in English. A mark that needs no narrowed space is let hang there in every document, which is not measured in English. An East Asian font there is not measured in English. ECMA-376 names no such condition. A document without an East Asian default font is most likely written with the English one, which is followed here. Evidence: synthetic documents (modes 14, 12 and omitted, compressPunctuation and doNotCompress) whose w:docDefaults name MS Mincho, Times New Roman, the minorHAnsi slot of the theme or no East Asian font, with w:lang absent, en-US, ja-JP or zh-CN, exported by both. Only the font decides: neither the language nor the theme language does, and under doNotCompress the mark alone follows the same condition. 36 documents exported in English (8,280 lines) break as here in 8,021 lines, and in 6,643 if every document gives way; 37 exported in Japanese (7,985 lines) in 6,276 and 7,717. Of 48 real documents without such a font exported in English, 10 come nearer and none goes farther. An East Asian font with w:lang en-US as the only language lets the spaces give way but hangs no mark there, which is not followed. A mark after East Asian text keeps its extension; it is not measured without such a font. w:wpJustification (Part 4 §14.8.3.56) lets a justified line hold text for an effective width 281/7200 wider and narrows it to fit. That algorithm is not implemented; with the setting on, the spaces and marks give way as with an East Asian default font, which gives the one real document that uses it Word\'s line ends.',
});

export const WORD_LATIN_LINE_END_MARKS_MODE15 = defineCompatibilityRule({
  id: 'word-latin-line-end-marks-mode15',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'controls-2545-hang',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Where word-overflow-punctuation-latin-parent-run lets a Latin `.` or `,` extend past the text limit (ECMA-376 §17.3.1.21), Word for Windows does so only below compatibility mode 15. One-parameter controls (40 paragraphs per mark whose right indent grows by 0.25 pt, the mark starting 3 pt inside the limit): with compatibility mode 15 or 16 the marked word leaves the line as soon as the mark crosses the limit, for left, center and right alignment, for overflowPunct on, off or absent, for Calibri at 9, 11 and 14 pt, Arial and Times New Roman, and with an East Asian language or theme language on the run, and with East Asian text later in the same run (each mark after a Latin letter); a comma after a digit (`1.414,` at 9pt in Times New Roman, left-aligned, indent steps of 1pt, modes 15 and 16) leaves in the same way, and after other text WORD_JUSTIFICATION_PUNCTUATION_HANG decides; with mode 11, 12, 14 or no mode it stays for one further mark advance (in the documents WORD_LATIN_LINE_END_ROOM names), and with overflowPunct off it does not. Inside a table cell the word leaves at the limit in mode 14 and in mode 15 (left alignment and a mark after a Latin letter measured; mode 16, which matched mode 15 in every paragraph control, and a mark after a digit, which matched one after a letter in every paragraph control, are taken with them). Other cell alignments and cells below mode 14 follow WORD_JUSTIFICATION_PUNCTUATION_HANG; modes outside 11 to 16, footers, endnotes and text boxes are not measured and keep the extension. Justified paragraphs are outside this rule: mode 14 hangs the mark, and mode 15 follows WORD_JUSTIFIED_INTERWORD_COMPRESSION.',
});

export const WORD_TOP_LINE_PUNCTUATION_COMPRESSION = defineCompatibilityRule({
  id: 'word-top-line-punctuation-compression',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'top-line-punctuation-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.43 topLinePunct compresses punctuation that starts a line without naming the characters; [MS-OE376] §2.1.68 limits it to Chinese, Japanese and Korean runs. Windows Word removes the leading half of the cell of a full-width opening mark (（「『【〔［｛〈《) that starts a line: the mark is drawn half a cell before the line start and the line has that half cell more room, which counts when the line is fitted and when it is aligned. Evidence: Windows Word 16.0.20625 controls (11 documents, 20-cell bands of MS Mincho with ja-JP East Asian language): each of those nine marks starts the paragraph, a soft-wrapped line and a line after a manual break, and the first line of a hanging-indent and of a first-line-indent paragraph, half a cell (5.04pt at 10pt) before the line start; a first line starting with （ keeps its twentieth cell up to half a cell (100 twips) of overflow and wraps it at 110 twips. The same holds with jc both, left, center (the line is centred half a cell narrower), right and distribute, with characterSpacingControl doNotCompress, compressPunctuation, compressPunctuationAndJapaneseKana and omitted, with balanceSingleByteDoubleByteWidth, in compatibility modes 14, 15 and omitted, and under a 12pt linesAndChars grid with charSpace 6752, where the half is that of the grid cell (6.84pt; overflow kept up to 137 twips, wrapped at 150). Only marks one character pitch wide were measured on such a grid; a mark of another size there, and every mark on such a grid without a positive pitch, is kept uncompressed. Without topLinePunct none of this happens. A lines-only grid, which leaves the character pitch alone, behaves as no grid: in a Word for Microsoft 365 PDF of a document under such a grid, paragraphs of 12pt text that start with （ under topLinePunct start 6pt before their start edge. Not compressed at a line start: 、。，．）」・ and U+3000 after a manual break, and quotation marks and ( set in the Latin face. Text boxes, table cells and paragraphs with tabs do the same: Windows controls of 10 documents (modes 14 and 15; body, fixed cells, AutoFit cells and text boxes; 10pt text, 17 paragraphs each with and without topLinePunct) start each leading mark half a cell early at a paragraph start and a soft wrap, left, centred, right and justified, with a hanging indent too. In a run with character spacing it is half of the spaced cell (5.5pt at 10pt and 1pt spacing). Tab stops keep their places, so the tab after such a mark is half a cell wider; a mark after a tab does not start the line and keeps its cell. A list label starts where it would without the half cell and only the text behind it moves (6 further documents, modes 14 and 15, body, cells and nested cells; suffix tab, space and nothing, and a bullet: `（` starts at 97 instead of 102pt and the label stays at 72pt; centred, the label starts a quarter cell later and the text a quarter cell earlier). An AutoFit column needs the half cell neither for its widest line nor for its least width (108 columns in modes 14 and 15; the least width of a paragraph with a tab grows with the wider gap instead, WORD_AUTOFIT_LEAST_WIDTH_UNITS). Unmeasured, and kept uncompressed: other languages, runs with ruby or fitText, frames, headers, footers and notes, right-to-left paragraphs and runs, kashida-justified paragraphs (jc lowKashida, mediumKashida, highKashida), vertical text, snapToChars grids, paragraphs laid out beside any float exclusion (whether a float narrows, offsets, splits or moves a line is known only after kinsoku chose what leads it), paragraphs holding a positional tab (§17.3.3.23) and paragraphs holding field result text (simple or complex fields, a complex field carried over from an earlier paragraph included; both anywhere in the source paragraph, before it is split at page and column breaks; the cached result runs carry formatting and languages the layout does not keep per run). Library policy, unmeasured: a mark is compressed only when it is a grapheme cluster of its own (UAX #29), read across segment and run boundaries, so a variation selector, emoji modifier or combining mark after it keeps its cell; a line starts at its first inked grapheme, so zero-width controls (ZWSP, ZWNJ, ZWJ, word joiner, zero-width no-break space) before the mark do not take its place. The half cell gives the line it leads a wider measure and changes nothing else: that line is laid out by the line breaker, kinsoku included, exactly as without topLinePunct in a measure wider by the half cell, and every other line in the plain measure. Without a grapheme segmenter nothing is compressed.',
});

/** The full-width opening marks {@link WORD_TOP_LINE_PUNCTUATION_COMPRESSION}
 * measured at a line start. */
export const WORD_TOP_LINE_COMPRESSED_PUNCTUATION: ReadonlySet<string> = new Set([
  '（', '「', '『', '【', '〔', '［', '｛', '〈', '《',
]);

/** Whether a paragraph with topLinePunct lies in the measured scope of
 * {@link WORD_TOP_LINE_PUNCTUATION_COMPRESSION}. */
export function wordTopLinePunctuationInScope(input: Readonly<{
  story: string;
  /** Content of a header or footer, text boxes and tables in it included. */
  headerFooter: boolean;
  framed: boolean;
  rtl: boolean;
  horizontal: boolean;
  grid: 'none' | 'lines' | 'linesAndChars' | 'snapToChars';
  /** The paragraph holds a positional tab (§17.3.3.23). */
  positionalTabs: boolean;
  /** The paragraph holds field result text: a simple field, or a complex
   * field's result (or part of one). */
  fields: boolean;
  /** The parser found either in the whole source paragraph, of which this
   * may be a piece split at a page or column break (__topLinePunctSourceExcluded). */
  sourceExcluded: boolean;
  /** The paragraph is justified by kashida (jc lowKashida, mediumKashida or
   * highKashida), whose line fit reserves room for kashida. */
  kashida: boolean;
}>): boolean {
  return (input.story === 'body' || input.story === 'textbox') && !input.headerFooter
    && !input.framed && !input.rtl && input.horizontal
    && input.grid !== 'snapToChars' && !input.positionalTabs && !input.fields && !input.sourceExcluded
    && !input.kashida;
}

/** Whether a run's East Asian language is one [MS-OE376] §2.1.68 names. */
export function wordTopLinePunctuationLanguage(language: string | undefined): boolean {
  return language !== undefined && /^(ja|zh|ko)(-|$)/i.test(language);
}

export const WORD_JUSTIFICATION_PUNCTUATION_HANG = defineCompatibilityRule({
  id: 'word-justification-punctuation-hang',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898-cjk-kin',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'Which paragraphs let an overflowPunct (§17.3.1.21) closing mark hang past the line end, and how many. lowKashida, mediumKashida, highKashida and thaiDistribute paragraphs never hang one: the mark stays inside the line and kinsoku moves the character before it down with it (from compatibility mode 14; before mode 14 the kashida types instead break their CJK text without kinsoku, a separate unimplemented rule, and thaiDistribute already pushes). Where the policy hangs none, no closing mark hangs, of any script. At most one mark hangs elsewhere: when the character after a hangable mark may not start a line either (。」), nothing hangs and kinsoku moves the character before the pair down. An East Asian mark bound to a number or Latin word hangs the same way: the word stays on the line when it fits without the mark. Evidence: Windows Word controls (MS Mincho 10pt, eastAsia ja-JP; five line widths around the mark), 」、，。． after 12, AB and Overview, across run seams, after a closing bracket, before 丙 and at the paragraph end, in modes 11, 12 and 14, with and without a linesAndChars grid, left, both, distribute, center and right, with kinsoku off, and in mode 15 under both and distribute; under compressPunctuation the marks before the hanging one give their room (`甲乙12」、`, `甲乙12、」` and `甲乙（12）` stay at 11pt of overflow, 1pt more than the hanging mark); the word moves down with the mark for ：！％々, with overflowPunct off, in table cells and in left-aligned mode 15 paragraphs. A no-break hyphen or no-break space between the word and the mark, or inside the word, changes nothing (12, 12-34, AB-CDE, 123-4567 and ABCDEF with either character and across a run seam, 5, 9 and 11pt of overflow, three files of 54 paragraphs in modes 14 and 15): the mark hangs at 5 and 9pt and the whole unit moves down at 11pt, unless under compressPunctuation a no-break space of it narrows, which is not followed. In a right-to-left paragraph the word moves down with its mark; Korean text is not measured for such words and keeps moving them down. Latin , and . after such a word hang where WORD_LATIN_LINE_END_ROOM lets them. Evidence: synthetic Windows Word 16.0.20527 controls blk-0898-cjk-kin-mode{none,11,12,14,15}, MS Mincho 12pt at the full 481.9pt width, every jc (left, both, distribute, low/medium/highKashida, thaiDistribute): 。 that fits at the last slot; 。, 、, 」, 々 and 。」 one slot past the margin; the same with eastAsia ja-JP, with overflowPunct off and with kinsoku off; and after a Latin label whose remainder leaves 4.5-6.3pt. Table cells, headers and footnotes: blk-0898-cjk-kincell-mode{none,11,12,14,15} repeat every row above inside a one-cell lrTb table with cell margins 0, with left/right margins 108 twips, and nested one level (each cell content width equal to the body width), and eight O1/O5 rows (every jc) in the default header and in a footnote. The header and footnote rows break exactly as the body rows in every mode. In every cell variant and every mode a table cell never hangs a mark: every row that hangs in the body (O1, O2, O3, O1j and PO1-PO3 under left, both and distribute; left only before mode 15) pushes the character before the mark instead, and with kinsoku off (N2) the mark starts the next line; every other row (kashida and thaiDistribute, 々, 。」, fitting marks) breaks exactly as in the body. Scope (admitted positively, everything else keeps the previous overflowPunct behaviour): CJK marks in ordinary (non-frame), left-to-right paragraphs with overflowPunct on and a measured alignment (left, both, distribute and the kashida and Thai types, with their Strict spellings start and justify; additionally center/right/end in the measured kinsoku-on version profiles below), in an lrTb section, at the top level of the main body, a header or a footnote, or, where no mark hangs, in a table cell of the main body whose authored text direction (and every enclosing cell) is horizontal and in a horizontal text box. Footers, endnotes, note separators, text boxes with rotated text or a rotated frame, frames, cells of headers and notes, rotated or other authored-vertical cells, upright tables of vertical sections, centred and right-aligned paragraphs outside those kinsoku-on profiles, right-to-left and vertical paragraphs are unmeasured and keep their hang, as do, where the policy hangs one mark, Latin and complex-script marks. A document grid makes no difference: Windows Word 16.0.20625 controls (MS Mincho 11pt, ja-JP, modes 14 and 15, doNotCompress and compressPunctuation, lines of 20 characters without a grid and on a lines, linesAndChars and snapToChars grid of charSpace 3194; left, both and center; 。, 。）, 」、 and 。」） after 19 and 20 characters) break the lines of all four alike, but for the snapToChars exception of mode 15 below and for 。」）, of which compressPunctuation keeps all three on the line except on a snapToChars grid. Text boxes: Windows Word 16.0.20625 controls in modes unset, 14 and 15 with doNotCompress, on a linesAndChars grid and with compressPunctuation (justified Japanese lines in the main body whose 、 overflows a box with zero insets by 1 to 8 pt) hang none: the character before the mark moves down with it, and with compressPunctuation a mark that fits half as wide stays inside. The character after the mark is taken across run seams. Every kashida and thaiDistribute row from mode 14 (and thaiDistribute in every mode) pushes (line 1 one character short of the capacity, line 2 starting with the character and the mark); both and distribute hang 。、」 in every mode and push 。」 and 々. Additional kinsoku-on controls in modes unset, 11, 12, 14 and 15 establish left/center/right and Strict start/end: nonjustified body text hangs one mark before 15 and pushes it in 15; horizontal table cells never hang. Windows Word 16.0.20625 width sweeps (Calibri and MS Mincho 11pt, w:eastAsia ja-JP, ko-KR and zh-TW, without a grid and, ko-KR, on a linesAndChars grid) agree for other marks and on a grid: left-aligned mode 15 paragraphs hang none (。 and 、 after kana, 。 after ╴, ％ after ·, 】 after 」), while mode 14 hangs one (on the grid 】 alone of ﹒」】). In en-US controls of the same build “bbbb|” and (bbbb|) are cut before the closing mark in a mode 15 paragraph, as is mmmmm|—” in a mode 15 table cell. Library policy, unmeasured: marks of right-to-left runs, a grid in the kashida, table cell and text box classes that hang none, and Latin marks under the kashida types and thaiDistribute follow the same policy. A snapToChars grid is the exception in mode 15: there every alignment hangs one mark, thaiDistribute and left included, outside table cells. Windows Word 16.0.20625 controls (MS Mincho 10pt, ja-JP, doNotCompress, lines of 137 to 144pt): left, thaiDistribute, both and distribute keep the 、 on the line whose last cell holds the character before it, table cells do not, and 」、 is moved down with the character before it once the 」 is outside; the same lines without a grid and on a linesAndChars grid hang under both and distribute only. In a header, which is off the grid (word-header-footer-off-line-grid), snapToChars makes no exception: of 12 header lines of 45 characters (left, right, center, both; 0, 3 and 8pt too long) in mode 15 those under both alone keep the 。, as on the other grids and without one. Explicit compressPunctuation and doNotCompress countercontrols retain this version/alignment result, so character-spacing compression is not its selector. This extension retains the previous paragraph-off and document-off behavior, including the separate unresolved paragraph-off line-breaking limitation (#2079), and does not extrapolate unmeasured modes.',
});

export const WORD_LINE_END_SPACES_START_NO_LINE = defineCompatibilityRule({
  id: 'word-line-end-spaces-start-no-line',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'spaces-after-hanging-mark-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 does not say where the spaces go that follow a line already full. Word keeps U+0020 on that line, whatever their number, also after a closing mark that hangs past its end (WORD_JUSTIFICATION_PUNCTUATION_HANG): they take no line at the end of a paragraph, and the text after them starts the next line at its edge. Windows Word controls (MS Mincho 11pt, ja-JP, modes 14 and 15, doNotCompress and compressPunctuation, without a grid and on lines, linesAndChars and snapToChars grids, both and left): one, two and six U+0020, in the run of the mark or a run of their own, after 。 in the twenty-first place of a line of twenty characters, and two and three after twenty and nineteen characters, at the paragraph end and before text. U+0020 and U+3000 mixed after twenty characters stay too, in any order (WORD_IDEOGRAPHIC_SPACE_LINE_END). Right-to-left lines are not measured and keep breaking there. LibreOffice starts the next line with the spaces after a hanging mark (headless PDF export of a text document), which is not followed: this library kept them on the line of the mark for its models before.',
});

export const WORD_JUSTIFIED_HANGING_MARK_OUTSIDE_BAND = defineCompatibilityRule({
  id: 'word-justified-hanging-mark-outside-band',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'justified-hanging-mark-line-end-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.21 lets one punctuation character extend past the text extents and §17.18.44 stretches or narrows a justified line, without saying whether the hanging mark counts in the width of that line. Word leaves it out: the text before the mark fills the band and the whole mark stands past it. It does so unless the gaps of the line can take the whole overflow; then they shrink and the mark stays inside. Below compatibility mode 15 with doNotCompress no gap shrinks for it, so the mark hangs however little the line overflows; with a compressing characterSpacingControl the gaps give up to the room of WORD_COMPRESSED_SPACE_LINE_FIT. In mode 15 the U+0020 of justified and distributed lines give up to a quarter of their natural width (WORD_JUSTIFIED_INTERWORD_COMPRESSION), also where East Asian text stands between them. Windows controls: in compatibility mode 14 every justified and distributed Latin first line whose comma hangs (Times New Roman, Arial and Verdana 9 pt, 18 spaces, lines with the comma 0.28 to 19.44 pt wider than the band) ends one comma past the band, within 0.3 pt, while the others end at the band; in blk-0898-cjk-kin (MS Mincho 12 pt, 。, 、 and 」 after kana, both and distribute, modes none, 11, 12, 14 and 15) the mark starts at the band end, and the automatic gap of WORD_EAST_ASIAN_AUTO_SPACE after a Latin word grows instead of closing. Below mode 15 the controls show the same stretch on left-aligned, centred and right-aligned lines whose mark hangs, which the renderer does not apply. Further Windows controls (16.0.20625, 10 pt, first lines overflowing by 0.5 to 10 pt, Latin and Japanese text with one to seven spaces, zero to four automatic gaps, ideographic spaces, list labels, run seams and fields): in mode 15 with doNotCompress three spaces of 2.5 pt between kana keep 、 inside at 0.5 and 1 pt (2.4 and 2.2 pt each) and let it hang at 2 pt, two spaces keep it inside at 1 pt and not at 3 pt, seven spaces keep a comma inside at 4 pt and not at 5 pt; in mode 14 the same marks hang at 0.5 pt; in mode 14 with compressPunctuation the half-wide mark stays inside while two automatic gaps give up 1 pt, or three spaces 1 pt, and the whole mark hangs from 3 pt. Whether automatic gaps lend room in mode 15 with doNotCompress is unmeasured; the renderer counts them as in the interword rule. The controls were made with a Japanese installation of Word. PDFs of 46 real documents from an English installation agree on the spaces: 18 justified mode 15 lines ending with a comma or full stop have narrowed spaces, down to 0.74 of the natural width, and keep the mark inside. No line there shows a Latin mark that hangs; WORD_LATIN_LINE_END_ROOM tells when one does beyond the quarter. Where the edge of a table cell or text box clips what stands past it (WORD_CELL_CONTENT_CLIP), a mark still admitted to hang there, which only unmeasured containers do, keeps counting in the line so that it is drawn. A line admitted by compression keeps its accepted compression, and right-to-left lines, which are unmeasured, keep counting the mark.',
});

export const WORD_OVERFLOW_PUNCTUATION_LATIN_PARENT_RUN = defineCompatibilityRule({
  id: 'word-overflow-punctuation-latin-parent-run',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'latin-ascii-punctuation-advance-boundary-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'Although [MS-OE376] §2.1.56 presents concrete punctuation sets by CJK language, Office-produced Latin boundary controls admit `.` and `,` beyond the ordinary word-fit extent. Controls at 9 and 14 points in Calibri and Arial instead wrap `)` and `}` with the word at the measured advance boundary; 10-point controls also wrap `!`, `%`, `:`, `;`, `>`, `?`, and `]`. Complex-script segments with no explicit RTL-primary bidi language retain their separate observed fallback; an explicit `ar-SA` bidi language is its counterexample. The mark hangs after the whole word, whatever font slots its characters take: a word with an accented letter or a curly apostrophe is several pieces here and no line parts them. Evidence: a justified French text of 292 pages in compatibility mode 11, doNotCompress, exported by Windows Word 16.0 with three note formats: words such as `prétentions.` stay with their mark 1.1 to 3.4pt past the end, and with the hang all 292 pages start as in Word (265 to 267 without it).',
});

export const WORD_FULL_WIDTH_CHARACTER_SPACING_SCOPE = defineCompatibilityRule({
  id: 'word-full-width-character-spacing-scope',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OE376] §2.1.562',
  },
  description: 'Interpret ST_CharacterSpacing as applying whitespace compression to full-width punctuation characters. This rule establishes only which characters are eligible; it does not define a universal compression amount.',
});

export const WORD_JAPANESE_PUNCTUATION_COMPRESSION_CELL = defineCompatibilityRule({
  id: 'word-japanese-punctuation-compression-cell',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'japanese-fullwidth-punctuation-compression-cell',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'Applies where no rule leaves the marks their cells: on snapToChars grids (elsewhere WORD_LINE_END_PUNCTUATION_OVERHANG below compatibility mode 15 and with an omitted mode, WORD_MODE15_CHARACTER_SPACING_KEEPS_PUNCTUATION_CELLS for unjustified and WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND for justified paragraphs in mode 15; this half-cell retention bounds the compression the first and the last admit). In the observed Japanese compatibility matrix, 、。 ，． and the closing forms 」』】）］｝ on a full ideographic-cell advance retain at least half of that cell. U+3017 and full-width !/? remain full-cell. A fontTable w:pitch value classifies the authored face for font selection; it is not a switch for document-level characterSpacingControl. Punctuation that the selected face already exposes on a smaller proportional advance is retained as measured rather than compressed a second time. Tight adjacent glyph ink can require a larger retained extent to prevent collision. This is an Office-observed compression amount, not a normative interpretation of ST_CharacterSpacing. Windows Word 16.0 build 16.0.20430 retest: Enabled and disabled outputs have identical advances in these unconstrained lines. MS Mincho and Meiryo retain 12pt cells; MS PMincho retains natural 7.92pt comma/period and 6pt closing-bracket advances, with 12pt lenticular/exclamation/question cells. No line-fit pressure is authored and no exact-source Mac PDF exists. These are natural-width counterexamples, not a measurement of the compressed half-cell minimum; do not report a Windows/Mac compression difference.',
});

export const WORD_MODE15_CHARACTER_SPACING_KEEPS_PUNCTUATION_CELLS = defineCompatibilityRule({
  id: 'word-mode15-character-spacing-keeps-punctuation-cells',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-031-japanese-grid',
    application: 'Microsoft Word for Microsoft 365',
    version: '16.0',
    platform: 'Windows 11 and macOS 26',
  },
  description: 'In compatibility mode 15 Word sets full-width punctuation at its natural cell in left-aligned, right-aligned and centred paragraphs under characterSpacingControl compressPunctuation and compressPunctuationAndJapaneseKana alike, so WORD_JAPANESE_PUNCTUATION_COMPRESSION_CELL does not apply there. Public corpus specimens docx-031-japanese-grid and docx-036-japanese-punctuation (mode 15, Noto Sans JP 9 pt, compressPunctuation; Word for Microsoft 365 PDF exports on Windows and macOS, which agree): every 、 and 。 and the marks of 「（例）」 and 「。」」 keep whole cells with no document grid, with a lines grid and with linesAndChars grids of charSpace 0 and -1161 (the first line of docx-031 section A is exactly 46 cells of 9 pt before A4), in left-aligned, right-aligned and centred lines. Compression does not fit such a line either: the off-grid docx-031 paragraph breaks after 51 cells (459 pt) on a 467.7 pt line, although compressing its ten eligible marks would have admitted the next character. The closing pairs in those lines (、「 ）」 。」 」」 」「) also keep full first cells, because their runs are not kerned (WORD_FIRST_OWNER_CLOSING_PAIR_ADVANCE). The issue #1660 controls agree (BIZ UDGothic 8.5 pt bold, 甲甲甲甲 + 乙乙 + 丙丙丙）): with compressPunctuation the line-final ） fits from 1975 twips in mode 14 but only from 2295 twips in mode 15, as with doNotCompress in mode 14 (wraps at 2210, fits from 2295); both mode-15 punctuation variants of those controls (24 widths, a closing parenthesis mid-line before U+0020 and line-final) match every Word wrap outcome with natural cells. Justified lines differ: in docx-036 section D (jc both, mode 15) Word narrows each mark of a line by about 1.45 pt so that the line keeps its words, a fit-driven amount that is not measured further; for justified and distributed paragraphs see WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND, for modes below 15 and an omitted mode WORD_LINE_END_PUNCTUATION_OVERHANG. Kana compression under compressPunctuationAndJapaneseKana is unmeasured in mode 15 and keeps its trailing-sidebearing removal.',
});

export const WORD_MODE15_JUSTIFIED_SHARES = defineCompatibilityRule({
  id: 'word-mode15-justified-shares',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'justified-mixed-line-admission-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.18.44 says that a justified line is spaced out to its margins, not how far one may run past its end and be narrowed. In compatibility mode 15 Word keeps the last unit of a both or distribute line that holds East Asian text when two things are true. (1) The line can give its overflow C: a quarter of every U+0020, the capacity of every mark (WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND, half of its cell) and half of every gap of WORD_EAST_ASIAN_AUTO_SPACE, the gap between the unit and an East Asian character that would start the next line included; a mark that ends the line and may hang (WORD_JUSTIFICATION_PUNCTUATION_HANG) gives its whole cell. (2) Narrowing the line takes no larger a part of what it can give than widening it without that unit would: C / shrink <= E / stretch, where E is the room the unit leaves and stretch is half of the U+0020 and all of the automatic gaps of the shorter line, without the ones before the unit, and a 64th of the em of the character for every boundary that WORD_JUSTIFIED_STRETCH_ORDER opens there beside an East Asian character or mark: any but the one after a U+0020 and the one that has an automatic gap; a fitText region or a ruby cell counts as one character, as in WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND. Nothing before the last tab of the line counts for either: 825 lines whose text follows a tab after eight heads (none, numbers, U+0020 inside or at the end, an automatic number) or three of them without a tab, C in 0.25pt steps, end as in Word, with every run within 0.35pt. The boundaries between Latin letters add nothing, and those of Hangul count where that rule opens them, not under both: of 152 decisions about the last syllable of 105 lines of a Korean document (both, w:wordWrap off, 12pt Batang) all are right this way and 145 if they count; for distribute, for Hangul in other documents and for Han in a Korean one that rule is followed without a measurement. The unit is what stands after the last place the line may end: one character, one with the marks bound to it, or a word. For a line without U+0020 this is the ratio of 32 of WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND. The line then gives C in this order: half of the mark that ends it where that is enough, the U+0020 up to their quarter, the other marks, the automatic gaps, as in WORD_LINE_END_PUNCTUATION_OVERHANG, with overflowPunct on and off. Evidence: Windows Word PDFs of self-authored paragraphs whose first line is made narrower by 0.25pt at a time (1.5pt in the last set): 3,290 lines with 1 to 12 spaces of Times New Roman or MS Mincho, none to four 、 and 8 to 32 ideographs; 2,616 lines with Latin words and digits between and after ideographs, automatic gaps on and off, sizes of 8.5 to 18pt also mixed on one line, character spacing, double spaces, distribute and zh-CN; 1,184 lines ending in 。 or ） with overflowPunct on and off; 1,080 lines with none to six spaces, with and without ） at the end, compressPunctuation on and off. The rule gives the line end of Word in all but 10 of the 8,170 and the position of every run within 0.45pt in 2,262 of the last 2,264. Two more sets, on linesAndChars grids of charSpace -1725 and 532 and without a grid: 2,200 lines of 20 and 40 ideographs with none to four numbers and none to two 、 of MS Mincho or MS PMincho, whose narrow 、 gives nothing, of which 2,193 end as in Word; 832 lines with spaces, or with a number or word at the end, of which 816 do. Most of the rest differ by one step of the measurement, 0.5pt or less, where the host does not tell the average width of the Latin face and the gap after it is a quarter of an em (WORD_EAST_ASIAN_AUTO_SPACE). A gap before a Latin character that would start the next line was not measured and is not counted. Which boundaries count comes from the sets above, from 304 lines such as 甲甲甲甲 a 乙乙 b 丙丙丙 and from 120 paragraphs of ideographs with ①, ②, Ⅳ, ㎡, →, ×, ± and ℃ between them, without a grid and with charSpace -1161 and 4096: with the widths these characters have in the PDF the rule gives 441 of 443 line ends, and 431 if only neighbouring East Asian characters count. Word takes a symbol that its Latin face lacks from a face of its own choice, whose width the document does not tell, so such a line can still end elsewhere. Not followed: under compressPunctuation without balanceSingleByteDoubleByteWidth every U+3000 inside the line first gives up to three quarters of its em, before any mark; no document at hand has this combination. Lines without East Asian text follow WORD_JUSTIFIED_INTERWORD_COMPRESSION, whose separator terms were measured there.',
});

/** Paragraphs governed by {@link WORD_MODE15_JUSTIFIED_SHARES}. */
export function wordJustifiedSharesApply(
  alignment: string | null | undefined,
  compat: Pick<DocxCompatProfile, 'justifiedInterwordCompression'>,
): boolean {
  return compat.justifiedInterwordCompression
    && (alignment === 'both' || alignment === 'justify' || alignment === 'distribute');
}

/** What a line of {@link WORD_MODE15_JUSTIFIED_SHARES} can give: a quarter of
 * its U+0020, the capacity of its marks and half of its automatic gaps. All
 * widths in one unit. */
export function wordJustifiedLineShrink(line: Readonly<{ spaces: number; marks: number; gaps: number }>): number {
  return line.spaces / 4 + line.marks + line.gaps / 2;
}

/** The admission of {@link WORD_MODE15_JUSTIFIED_SHARES}: may a line keep its
 * last unit and run `overflow` past its end? `room` is what the line without
 * that unit leaves, `gaps` the U+0020 and automatic gaps of that shorter line
 * and `boundaryEms` the em sizes at its boundaries beside East Asian
 * characters, summed. All widths in one unit. */
export function wordJustifiedSharesAdmit(line: Readonly<{
  overflow: number; shrink: number; room: number; spaces: number; gaps: number; boundaryEms: number;
}>): boolean {
  const stretch = line.spaces / 2 + line.gaps + line.boundaryEms / 64;
  return line.overflow <= line.shrink + 1e-6 && line.overflow * stretch <= line.shrink * line.room + 1e-6;
}

/** Compatibility projection governed by
 * {@link WORD_MODE15_CHARACTER_SPACING_KEEPS_PUNCTUATION_CELLS}: the document
 * gate (compatibility mode 15) and an unjustified paragraph alignment, the
 * measured class. Justified and distributed alignments compress on demand
 * ({@link WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND}). */
export function wordCharacterSpacingKeepsPunctuationCells(
  compat: Readonly<{ characterSpacingKeepsPunctuationCells: boolean }>,
  alignment: string | undefined,
): boolean {
  return compat.characterSpacingKeepsPunctuationCells
    && (alignment === undefined || alignment === 'left' || alignment === 'start'
      || alignment === 'center' || alignment === 'right' || alignment === 'end');
}

export const WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND = defineCompatibilityRule({
  id: 'word-mode15-justified-punctuation-on-demand',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'justified-punctuation-compression-admission-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'In compatibility mode 15 under characterSpacingControl compressPunctuation or compressPunctuationAndJapaneseKana, a justified (both) or distributed paragraph sets full-width punctuation at its natural cell and compresses it only to fit a line that would otherwise overflow. Windows Word controls (MS Mincho 10 and 12 pt, no grid and a linesAndChars grid of charSpace 6752, run spacing -0.5, 0, +0.5 and +2.5 pt, balanceSingleByteDoubleByteWidth on and off, 10, 20 and 40 cells per line with one, two or four 、 or a （ ）pair inside the line; each paragraph narrows its first line by a swept overflow C below the natural width of its N cells) keep the N-th cell on the line exactly when (1) C does not exceed half the advance of every mark on the line, its run spacing included, summed, (2) C is less than the advance p of that cell, and (3) (C / k) x (N - 2) <= 32 x (p - C), k being the number of marks: the compression each mark takes against the expansion each of the N - 2 gaps of the shorter line would take, at a fixed ratio of 32 (1890 of 1890 observations; the grid adds its pitch to p and to the marks alike, and distribute matches both). A second Windows Word round (16.0.20625; MS Mincho 9 pt on linesAndChars grids of charSpace -3426, -1161, 0, 2000 and 6752, autoSpaceDE/DN off and on, balanceSingleByteDoubleByteWidth off and on, two 、 with or without a 3- to 8-digit unit mid-line or as the last unit) refines the terms: the capacity of a mark is half of its gridded cell (half the em plus half the grid delta, less on a narrowed grid); a grapheme that continues a Latin word (an ASCII letter or digit after another) is no cell, so a word counts once in N and a trailing word is the candidate cell p whole. With these terms 3341 of the 3342 rows without automatic spacing match (the miss is a line that fits without compression). A line with a U+0020 or a WORD_EAST_ASIAN_AUTO_SPACE gap follows WORD_MODE15_JUSTIFIED_SHARES. The glyph part of the capacity of a mark is exactly the compression the unconditional path settles for it after all of its passes (eligibility, ink clearance against the next glyph, closing-pair retention, contextual floors), deferred and applied at the same place, so an admitted line never paints more than that path would; only blank space is added (half the run spacing, half the grid delta, the automatic gap). That path compresses neither ・：；, an opening bracket nor 〕〉》”’. Their capacity is the same half cell, no more than the blank measured beside their ink: ・：； give a quarter of the cell on each side of the ink an opening bracket half of it before the ink, which closes only where text precedes the mark on the line, and a closing one half of it after the ink. A fourth Windows Word round (16.0.20625; MS Mincho, MS Gothic, Yu Mincho, Yu Gothic and Meiryo 10 pt, 20 cells per line, one to four of ・：；、（） alone, mixed and adjacent, 792 rows) matches this in every row: one ・ gives up to 5 pt, half of it on each side, two marks of any kind 7.5 pt, four 8.5 pt, all in equal shares; a ・ that starts the paragraph gives only 2.5 pt after its ink; ！ and ？ give nothing, nor do the narrow ・ and 、 of MS PMincho. A further round with one mark each in MS Mincho (43 marks) gives 5 pt for （「『【［｛〔〈《“‘, ）」』】］｝〕〉》”’, 、。，．and ・：；, on the side named, and nothing for 〖〗！？‥…―ー〜々／＝％. In a run whose East Asian language is Korean 、 。 and ・ give nothing, while the closing and opening marks and ，．：； give as in Japanese (22 marks, one per line without spaces, Batang 12 pt, the first line 0, 2, 4 and 5.5 pt too wide, docDefaults eastAsia ko-KR and ja-JP with runs of either: the language of the run decides; the same for 、 and 。 in distributed lines); before mode 15 this is not measured and not applied. The blank before the ink belongs to the mark, not to the text before it: in a further round (one mark behind a space, a full stop, a comma, i, 1, I, W, ii or No. of Times New Roman; （「『【〔［｛〈《“ and ・：；; 1322 rows in mode 15 and twice as many in mode 14) a （ moves by its full half cell even where the character before it is narrower, so it starts before a full stop, which keeps its place. The same round in table cells with tbRl, btLr and tbRlV text (rows of exact height, 10 cells, one or two marks; 528 rows, a third of them left-aligned) follows the horizontal rule in every row. Where a ・ ends the line, Word keeps the mark in place until half of it stands past the line end and this rule moves it by half the overflow at once (up to 1.25 pt). A mark hanging past the line end, however the line was built, takes no share of the admitted compression, and a fitText region keeps its fixed width and lends no capacity, as does a ruby run, whose cell keeps the width of its guide (a shorter base would let the guides overlap); a tab is a hard boundary, so only what follows the last tab on the line lends capacity. A third Windows Word round (16.0.20625; 10 pt cells, a 36 pt default interval, 、 before default, right and left stops and before margin- and indent-centered positional tabs, 35 rows) resolves every stop from the pen at the natural cell of the marks: the default stop after 80 units of text with one 、 is the one past 80, and text before a left stop does not compress to reach it. A positional tab whose target that pen has passed stays on the line with no width when the pen and the cell after the tab at their unconditional compression would reach the target (every centered row kept one line, the cell at the natural pen). A fitText region, ruby cell, inline picture or inline equation that overflows the line is one more cell and itself the candidate cell p, so the marks before it compress to keep it; on the line it counts once in N, whatever its graphemes (a 40-unit region or picture after 甲、乙 in a 95-unit band stays on the line with the 、 five units narrower). A line kept by an admitted overflow ends before a tab of any kind, on the bidi path too, since the tab would take away the capacity the admission spent. Admission counts marks, capacity, cells and the candidate cell over exactly the text the fit measured. A Latin word split by a formatting seam is still one word, and a head admitted by this rule is placed at its compressed advance, also in a gap beside a float. Every line that fits without compression keeps every mark whole; an admitted line takes C from its marks in proportion to their capacity (Word shows equal shares per mark). A mark with positive w:spacing, which the unconditional path does not compress (WORD_AUTHORED_CHARACTER_SPACING_PITCH_PRIORITY), gives half of its whole advance (one ・ or 、 of 10 pt up to 5 pt with 0.5 pt spacing and 6 pt with 2.5 pt). In (3) a mark that gives less than half a cell counts by what it gives: a ・ that starts the line one half, and a kana, which under compressPunctuationAndJapaneseKana gives a sixteenth of the em, one eighth (239 rows with 1 to 14 kana, alone and with a ・). A closing mark that ends the line is outside this rule: it hangs (WORD_JUSTIFICATION_PUNCTUATION_HANG). Vertical lines (a tbRl section, a tbRl table cell, an eaVert text box; Windows Word 16.0.20625, both and left, with and without compression) take the same rule. snapToChars grids and the kashida and Thai alignments are not measured and keep the previous unconditional compression.',
});

/** Paragraphs governed by {@link WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND}:
 * the mode-15 document gate and a justified or distributed alignment. */
export function wordJustifiedPunctuationOnDemand(
  compat: Readonly<{ characterSpacingKeepsPunctuationCells: boolean }>,
  alignment: string | undefined,
): boolean {
  return compat.characterSpacingKeepsPunctuationCells
    && (alignment === 'both' || alignment === 'justify' || alignment === 'distribute');
}

export const WORD_LINE_END_PUNCTUATION_OVERHANG = defineCompatibilityRule({
  id: 'word-line-end-punctuation-overhang',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'punctuation-line-end-overhang-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Before compatibility mode 15 (11, 12, 14 and an omitted mode measured alike), under characterSpacingControl compressPunctuation or compressPunctuationAndJapaneseKana, full-width punctuation keeps its natural cell in every alignment and is compressed only to keep content on a line that would otherwise overflow. The first cell that crosses the line end stays when it passes the end by at most half of the cell before it, that cell with its run spacing and grid delta: half of a 9, 10, 12, 16 or 20pt cell, 2.5pt after a 10pt digit, whatever the size of the crossing cell itself. What may not be separated from that cell follows it: the letters of a Latin word whose first letter is inside the line, the character after an opening bracket, and marks that begin no line. All of it stays only as far as the marks on the line give way: each half of its cell, by the marks and on the sides of WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND, and each automatic East Asian/Latin gap half of its width; under compressPunctuationAndJapaneseKana a full-width kana gives a sixteenth of the em. An automatic gap counts with the cell before it: a single letter after an ideograph and a 2.5pt gap stays 5.9pt over the end and not 6.4pt, an ideograph after an ideograph 4.9pt and not 5.4pt, also where a gap precedes the two (10pt, balanceSingleByteDoubleByteWidth). A ・：； at the end gives nothing, unless a mark that begins no line follows it there. A Latin `.` or `,` after such a mark hangs besides, and the marks take the rest: 12pt MS Mincho that ends in ・. 」. 、. 。. ・, or 」, stays up to 8.6pt of overflow and leaves at 9.6pt, half a cell and the 3pt of the mark, and ・) stays at 5.6pt and leaves at 6.6pt; where the Latin mark ends the paragraph it stays inside (5.6 and 6.6pt). Windows controls of a Japanese installation in mode 14, left and justified, with and without a linesAndChars grid of charSpace 0; earlier modes and an omitted one are taken with mode 14 there, but with an omitted mode the U+0020 beside the marks give nothing (WORD_COMPRESSED_SPACE_LINE_FIT). A mode above 15 is not measured and is taken with mode 15, whose rules (WORD_MODE15_CHARACTER_SPACING_KEEPS_PUNCTUATION_CELLS, WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND) then apply. An overflow is taken in this order: by half of the closing mark that ends the line, where that alone is enough; otherwise by the U+0020 of the line (WORD_COMPRESSED_SPACE_LINE_FIT), then by its other marks in equal shares, then by the gaps, and the last mark keeps its whole cell; where they are not enough, by half of the last mark and the rest in the same order; and where that is not enough either, the last mark hangs whole (WORD_JUSTIFICATION_PUNCTUATION_HANG) and the others take what the line without it still exceeds. Where the last mark may hang, its half is given whole or not at all, so that a justified line is stretched over what is left. With overflowPunct off the last mark gives first, up to its half and no more than the overflow, whatever the others could take, and never hangs. Windows controls (12pt MS Mincho, a justified and a left-aligned line of ideographs with none, one, two or four U+0020 and one to four 、 before a 。 or ）, the band 1.5pt narrower at each step, overflowPunct on and off, 1,440 lines) follow this in every line, up to 18pt of overflow, the limit of the first sentence with the hanging mark. Evidence: Windows Word PDF exports of self-authored pages with MS Mincho text, one property changed at a time, the first line narrowed in steps of 0.25 to 1pt: 11,867 lines with one to seven marks, words of 1 to 10 digits, bracketed units, sizes of 9 to 20pt, run spacing of -0.5 to 2.5pt, linesAndChars grids of charSpace -1161 and 6752, automatic gaps on and off, balanceSingleByteDoubleByteWidth, every alignment and the second line of a paragraph. An AutoFit column counts each mark with its whole cell, for its widest line and for its least width (74 cells in each of the modes 12, 14 and 15). Known to differ: a ・ or ： that starts a line gives 5pt of a 10pt cell in Word, half of it into the margin, and 2.5pt here; an object or fitText region that overflows is not kept, which is not measured. Vertical lines (a tbRl section, a tbRl table cell, an eaVert text box) take the same rule. snapToChars grids and the kashida and Thai alignments are not measured and keep the unconditional compression of WORD_JAPANESE_PUNCTUATION_COMPRESSION_CELL.',
});

/** The rule by which marks keep their natural cell and are compressed only to
 * keep content on a line: {@link WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND}
 * (`gaps`) or {@link WORD_LINE_END_PUNCTUATION_OVERHANG} (`overhang`). */
export type WordPunctuationOnDemand = 'gaps' | 'overhang';

/** The paragraphs the two rules were measured on, shared by measurement and
 * intrinsic sizing: in mode 15 the paragraph gate of
 * {@link wordJustifiedPunctuationOnDemand}, before it every measured alignment,
 * under characterSpacingControl compressPunctuation or
 * compressPunctuationAndJapaneseKana, on horizontal and vertical lines alike.
 * A snapToChars grid keeps the unconditional compression. */
export function wordPunctuationOnDemand(
  environment: Readonly<{
    compat: Readonly<{ characterSpacingKeepsPunctuationCells: boolean }>;
    characterSpacingControl?: string;
  }>,
  alignment: string | undefined,
  snapToCharsGrid: boolean,
): WordPunctuationOnDemand | undefined {
  if ((environment.characterSpacingControl !== 'compressPunctuation'
      && environment.characterSpacingControl !== 'compressPunctuationAndJapaneseKana')
    || snapToCharsGrid) return undefined;
  if (wordJustifiedPunctuationOnDemand(environment.compat, alignment)) return 'gaps';
  const measured = { characterSpacingKeepsPunctuationCells: true };
  return !environment.compat.characterSpacingKeepsPunctuationCells
    && (wordJustifiedPunctuationOnDemand(measured, alignment) || wordCharacterSpacingKeepsPunctuationCells(measured, alignment))
    ? 'overhang' : undefined;
}

/** The total of {@link WORD_LINE_END_PUNCTUATION_OVERHANG}: whether the marks of a line, and
 * half of its automatic gaps, can take `overflow`. All widths in one unit. */
export function wordLineEndOverhangWithinCapacity(
  overflow: number,
  line: Readonly<{ capacity: number; marks: number; gaps: number }>,
): boolean {
  return line.marks > 0 && overflow <= line.capacity - line.gaps / 2 + 1e-6;
}

/** What the parts of a line give for `overflow`, each at most its own room:
 * {@link WORD_LINE_END_PUNCTUATION_OVERHANG}. `endMark` is the half cell of the
 * closing mark that ends the line, taken whole or not at all, the line then
 * standing short of its band; `endMarkFirst` where that mark may not hang and
 * gives first what is needed.
 * All widths in one unit. */
export function wordLineOverflowShares(
  overflow: number,
  room: Readonly<{ endMark: number; spaces: number; marks: number; gaps: number }>,
  endMarkFirst: boolean,
): Readonly<{ endMark: number; spaces: number; marks: number; gaps: number }> {
  const inner = room.spaces + room.marks;
  const endMark = endMarkFirst ? Math.max(0, Math.min(overflow, room.endMark))
    : overflow > 0 && (overflow <= room.endMark + 1e-9 || overflow > inner + 1e-9) ? room.endMark : 0;
  let rest = Math.max(0, overflow - endMark);
  const take = (px: number): number => {
    const share = Math.min(px, rest);
    rest -= share;
    return share;
  };
  return { endMark, spaces: take(room.spaces), marks: take(room.marks), gaps: take(room.gaps) };
}

/** The admission of {@link WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND}: may a
 * line whose natural width overflows by `overflow` keep its last cell (of
 * advance `cell`), given `marks` compressible marks of total `capacity` and
 * `cells` cells, that last one included? All widths in one unit. */
export function wordJustifiedPunctuationCompressionAdmits(input: Readonly<{
  overflow: number;
  capacity: number;
  marks: number;
  cells: number;
  cell: number;
}>): boolean {
  const { overflow, capacity, marks, cells, cell } = input;
  if (!(overflow > 0)) return true;
  if (marks <= 0 || overflow > capacity + 1e-9 || !(overflow < cell)) return false;
  return (overflow / marks) * Math.max(0, cells - 2)
    <= WORD_JUSTIFIED_PUNCTUATION_EXPANSION_RATIO * (cell - overflow) + 1e-9;
}

const WORD_JUSTIFIED_PUNCTUATION_EXPANSION_RATIO = 32;

export const WORD_AUTHORED_CHARACTER_SPACING_PITCH_PRIORITY = defineCompatibilityRule({
  id: 'word-authored-character-spacing-pitch-priority',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'authored-character-spacing-punctuation-pitch',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'When a run authors a positive w:spacing character pitch, Word preserves that expanded pitch instead of additionally applying the document-level punctuation whitespace compression. Omitted, zero, or overlapping run spacing leaves characterSpacingControl active. Paragraphs whose marks are compressed only on demand are outside this rule (WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND, WORD_LINE_END_PUNCTUATION_OVERHANG: Windows Word compresses marks of runs with +0.5 and +2.5 pt spacing there).',
});

export const WORD_SOURCE_RUN_SPACE_SEQUENCE = defineCompatibilityRule({
  id: 'word-source-run-space-sequence',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'source-run-space-sequence-wrap-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'At a source-run boundary, Word keeps a space-only continuation attached when the preceding run already ends in a space. A single leading space in a distinct run without a preceding space remains a break opportunity. This isolates source-boundary compatibility from the ordinary UAX #14 LB7 handling within one authored run.',
});

export const WORD_BALANCED_SPACE_CELL = defineCompatibilityRule({
  id: 'word-balanced-space-cell',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'balanced-space-neighbour-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.15.3.3 balanceSingleByteDoubleByteWidth asks for a 1:2 ratio between single-byte and double-byte character widths without saying what becomes of a proportional U+0020. With it on, Word sets every U+0020 half an East Asian cell of its own font size wide, except one that stands alone between two characters set in the Latin (ascii or hAnsi) font, which keeps its natural width. Windows Word 16.0.20625 controls (16 documents with it, three without, 7737 paragraphs; no compatibility mode, 12, 14 and 15; no grid, a lines grid, linesAndChars at charSpace -1161 and 4096; doNotCompress and compressPunctuation; with and without useFELayout) give 5.04pt at 10pt beside ideographs, kana, half-width katakana, Hangul, full-width letters and marks, on either side of the space and in runs of two to four spaces also between Latin letters, and the natural 2.52pt between Latin letters, digits and punctuation. The class is the font slot, not the character: 36 characters whose slot depends on w:hint (quotation marks, ellipsis, dashes, Greek, Cyrillic, circled digits, arrows, geometric shapes, Latin-1 symbols) leave the space natural in the Latin font and widen it with the eastAsia hint, and U+00E9 and U+00A5, which stay in the Latin font, do not widen it. A tab, an inline picture, a manual break, the start of the paragraph, U+3000, U+00A0 and a footnote or endnote reference mark on one side, the mark in the note itself included, widen the space as well; fields, bookmarks, hidden text, run seams and anchors do not separate its neighbours; a w:sym character of a symbol font counts as Latin. The width does not depend on the Latin face (natural spaces of 2.25 to 6.00pt), the East Asian face, the neighbours\' sizes, the hint or language of the run, the alignment or the automatic gaps; §17.3.2.43 w:w scales it, linesAndChars adds half its delta (WORD_BALANCED_LINES_AND_CHARS_GRID_DELTA) and §17.3.2.35 w:spacing is added twice, as after a double-width character (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH). AutoFit columns take the same widths. Such a space never gives way: neither a justified line of mode 15 nor compressPunctuation below it narrows it, and only the spaces between Latin characters do. A justified line that is stretched widens the natural spaces first (WORD_JUSTIFIED_STRETCH_ORDER). Not covered: snapToChars, where the width depends on the side of the East Asian neighbour; U+00A0 itself, which takes the half cell only in some runs with U+0020, and a space after one, which the renderer leaves natural between Latin characters; a space at the end of the paragraph, treated like one before a break; spaces within complex-script text; Hebrew and Arabic letters without w:rtl, which widen a space beside them. The Mac controls of runs of two, four and eight spaces (Word 16.111.1) agree.',
});

/** Whether a run of `count` U+0020 takes the half cells of
 * {@link WORD_BALANCED_SPACE_CELL}: all but a single one between two
 * characters set in the Latin font. */
export function wordBalancedSpaceCellApplies(count: number, latinBefore: boolean, latinAfter: boolean): boolean {
  return count > 1 || (count === 1 && !(latinBefore && latinAfter));
}

/** Evidence-bounded grid scope governed by
 * {@link WORD_BALANCED_SPACE_CELL}. `snapToChars` has a separate
 * Microsoft-documented block/cell allocator and is outside this observation. */
export function wordBalancedSpaceCellAdjustmentApplies(
  gridType: string | null | undefined,
): boolean {
  return gridType !== 'snapToChars';
}

export const WORD_BALANCED_LINES_AND_CHARS_GRID_DELTA = defineCompatibilityRule({
  id: 'word-balanced-lines-and-chars-grid-delta',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'balance-grid-delta-character-class-sweep',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'With balanceSingleByteDoubleByteWidth on a linesAndChars grid, Word adds the whole charSpace to a double-width character and half of it to a single-width one. The classes are those of WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH, by the character and by the kana widths of the face that draws it. Windows controls measure 840 characters (JIS X 0208 rows 1-8, the NEC row 13, Latin-1, half-width kana, samples of the CJK extensions and compatibility blocks) in six East Asian faces and 80 in four Latin faces, four times each, at charSpace 0, 4096 and -1725. In the three faces whose kana are one em wide, every character outside the always-double class that takes the whole has a glyph one em wide, and the one-em glyphs that take half are Latin-1 and one Hangul syllable of a fallback face; so ideographs, kana, U+3000, circled digits and symbols take the whole there. In the three faces with proportional kana, kana, U+3000, circled digits and symbols take half even where the glyph is one em wide, and ideographs, full-width forms and the CJK brackets take the whole. Every character of the Latin faces takes half, dashes, quotation marks and Greek included. A second matrix has the same classes in compatibility modes none, 14 and 15 and with run spacing of -0.5 and 1pt, and the line ends of 192 paragraphs per file; without the setting every character takes the whole. A turned table cell has them too. The automatic gap beside East Asian text grows by a quarter of the whole in every face. A character outside the inventory, U+2010, U+2020 and U+2021 (issue #2621), and one whose face the host does not establish keep the share of their text: the whole in East Asian text, half in Latin text. Complex-script text and other high-ANSI scripts are unmeasured and keep the grid\'s own pitch, as do lines that do not run horizontally outside turned cells, fitText runs and vertical sections for their single-width East Asian characters.',
});

export const WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH = defineCompatibilityRule({
  id: 'word-balanced-run-spacing-double-width',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'balance-run-spacing-character-class-sweep',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.15.3.3 balanceSingleByteDoubleByteWidth asks for a 1:2 ratio between single-byte and double-byte character widths without saying how §17.3.2.35 run character spacing takes part. With it on, Word adds the authored w:spacing twice after a double-width character and once after any other, whatever the grid (none, lines, linesAndChars at negative/zero/positive charSpace), compatibility mode (none, 12, 14, 15), characterSpacingControl or size; without it every character takes the spacing once. Which characters are double width was measured per character: Windows Word 16.0.20625 controls set every JIS X 0208 row 1-8 character, the Unicode variants Japanese text uses, a sample of 25 CJK unified ideographs and the cp932 single-byte set three times at spacing 0 and +2.5pt in eight East Asian faces (four whose kana are all one em wide, four with proportional kana; 5832 observations, every k within 0.3 of 1 or 2). Three classes fit 5823 of them. Ideographs, full-width forms (U+FF01-FF5F, U+FFE0-FFE5), the CJK brackets U+3008-3011/3014-3015, U+30FB, U+309B/309C and U+31F0 are double in every face, at any advance (proportional full-width Latin included). Latin-1, half-width kana, ASCII and U+FF60 are single in every face, even where the glyph is one em wide. Every other measured character (kana, U+3000, CJK symbols, Greek, Cyrillic, box drawing, arrows, mathematical and general punctuation) is double only when every kana of the face that draws it is exactly one em wide and its own glyph is exactly one em wide, and single otherwise: in a face with proportional kana an em-wide circle or Greek capital is single, and in a face with em-wide kana a proportional Greek letter or a Cyrillic letter 1.3% wider than the em is single. A pair of faces with identical glyph, hmtx and vmtx data for those characters but different kana widths disagree, so no per-glyph font table decides it; the face is judged by its kana, measured in the face that draws the character. Unmodelled: U+2010, U+2020 and U+2021 are double in three faces with proportional kana whose glyphs for them are half an em, and single in two others (issue #2621); they, U+0020 in an East Asian face, and every character outside the measured inventory take the spacing once, as without the setting. The circled digits, Roman numerals, unit and other symbols of the NEC row 13 and the CJK extension and compatibility ideographs follow the em-wide class: measured for the grid delta (WORD_BALANCED_LINES_AND_CHARS_GRID_DELTA), where the enclosed, compatibility and extension blocks are taken whole from samples that all agree, and confirmed for the spacing on a circled digit and a Roman numeral at -0.5 and 1pt in two em-wide and two proportional faces. The text of a rotated table cell (tbRl, btLr and tbRlV, upright ideographs included) takes the spacing of a horizontal line, and its lines break by it: Windows controls of ideographs, em-wide kana, Latin and mixed text at -0.7, 0, +1 and +2.5pt, with the setting on and off, no grid and linesAndChars +3686, modes 14 and 15, have the pitches of a horizontal cell in all three directions (384 rotated texts, differences up to 0.03pt), and six ideographs of -0.7pt fit a 56pt cell only with the setting. A further round (mode 15, the same settings and grids, 第12回会議 and 確認AB項目) shows the automatic gap at a quarter of the cell with its doubled spacing there as well (32 rotated texts beside the horizontal ones, differences up to 0.03pt). Other lines that do not run horizontally (a vertical section, tbRl or btLr, and every quarter-turned text box, also a cell inside one), fitText and complex-script runs keep single spacing, and their automatic gap keeps WORD_EAST_ASIAN_AUTO_SPACE (unmeasured). The automatic East Asian/Latin gap (WORD_EAST_ASIAN_AUTO_SPACE) then counts the spacing of the character before it as often: (size + grid delta + k*s)/4, as Windows controls of East Asian/Latin pairs with spacing on either side under no grid and linesAndChars -1161/+4096 show (without the setting they show (size + grid delta + s)/4). After a Latin letter or digit k is 2 as well: that gap is half of its half-em cell with the spacing (Times New Roman 10.5pt at -0.5, 1 and 2pt: 2.4, 3.2 and 3.6pt). Line fitting counts the spacing after the line\'s last character too: a 20-character line fits from 3927 twips and not at 3925. A half-cell U+0020 (WORD_BALANCED_SPACE_CELL) takes the spacing twice.',
});

/** Faces whose kana advance probe stays within this share of the em are
 * judged one em wide: under a 2048-unit em this is half a font unit, so
 * a glyph one unit wider or narrower is not em-wide. */
export const WORD_BALANCED_RUN_SPACING_EM_TOLERANCE = 1 / 4096;

/** The kana probe of {@link WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH}: the
 * JIS X 0208 hiragana and katakana (rows 4 and 5). */
export const WORD_BALANCED_RUN_SPACING_KANA_PROBE = String.fromCodePoint(
  ...Array.from({ length: 0x3093 - 0x3041 + 1 }, (_, index) => 0x3041 + index),
  ...Array.from({ length: 0x30f6 - 0x30a1 + 1 }, (_, index) => 0x30a1 + index),
);

/** Inclusive code point ranges, as pairs, that
 * {@link WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH} measured double in every
 * face. U+4E00-9FFF is the block the 25 sampled ideographs come from; all
 * 25 doubled, as ECMA-376 §17.15.3.3 has every double-byte character take
 * twice the width of a single-byte one, so the block is taken whole. */
const BALANCED_RUN_SPACING_ALWAYS_DOUBLE: readonly number[] = [
  0x3008, 0x3011, 0x3014, 0x3015, 0x309B, 0x309C, 0x30FB, 0x30FB,
  0x31F0, 0x31F0, 0x4E00, 0x9FFF, 0xFF01, 0xFF01, 0xFF03, 0xFF06,
  0xFF08, 0xFF5F, 0xFFE0, 0xFFE3, 0xFFE5, 0xFFE5,
];

/** Inclusive code point ranges, as pairs, that
 * {@link WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH} measured double only in a
 * face whose kana are one em wide and only where their own glyph is one em
 * wide. Each range holds measured code points only; a gap between ranges is
 * a code point outside the inventory. U+2010, U+2020 and U+2021 are left out
 * on purpose: three faces with proportional kana double them and two do not,
 * which neither class explains (issue #2621), so they keep single spacing. */
const BALANCED_RUN_SPACING_EM_GLYPH_DOUBLE: readonly number[] = [
  0x0391, 0x03A1, 0x03A3, 0x03A9, 0x03B1, 0x03C1, 0x03C3, 0x03C9,
  0x0401, 0x0401, 0x0410, 0x044F, 0x0451, 0x0451, 0x2014, 0x2016,
  0x2018, 0x2019, 0x201C, 0x201D, 0x2025, 0x2026, 0x2030, 0x2030,
  0x2032, 0x2033, 0x203B, 0x203B, 0x2103, 0x2103, 0x2116, 0x2116,
  0x2121, 0x2121, 0x212B, 0x212B, 0x2160, 0x2169, 0x2170, 0x2179,
  0x2190, 0x2193, 0x21D2, 0x21D2, 0x21D4, 0x21D4, 0x2200, 0x2200,
  0x2202, 0x2203, 0x2207, 0x2208, 0x220B, 0x220B, 0x2211, 0x2211,
  0x221A, 0x221A, 0x221D, 0x2220, 0x2225, 0x2225, 0x2227, 0x222C,
  0x222E, 0x222E, 0x2234, 0x2235, 0x223D, 0x223D, 0x2252, 0x2252,
  0x2260, 0x2261, 0x2266, 0x2267, 0x226A, 0x226B, 0x2282, 0x2283,
  0x2286, 0x2287, 0x22A5, 0x22A5, 0x22BF, 0x22BF, 0x2312, 0x2312,
  0x2460, 0x2503, 0x250C, 0x250C, 0x250F, 0x2510, 0x2513, 0x2514,
  0x2517, 0x2518, 0x251B, 0x251D, 0x2520, 0x2520, 0x2523, 0x2525,
  0x2528, 0x2528, 0x252B, 0x252C, 0x252F, 0x2530, 0x2533, 0x2534,
  0x2537, 0x2538, 0x253B, 0x253C, 0x253F, 0x253F, 0x2542, 0x2542,
  0x254B, 0x254B, 0x25A0, 0x25A1, 0x25B2, 0x25B3, 0x25BC, 0x25BD,
  0x25C6, 0x25C7, 0x25CB, 0x25CB, 0x25CE, 0x25CF, 0x25EF, 0x25EF,
  0x2600, 0x2600, 0x2602, 0x2602, 0x2605, 0x2606, 0x2640, 0x2640,
  0x2642, 0x2642, 0x2660, 0x2660, 0x2668, 0x2668, 0x266A, 0x266A,
  0x266D, 0x266D, 0x266F, 0x266F, 0x2713, 0x2713, 0x2715, 0x2715,
  0x2776, 0x2776, 0x3000, 0x3003, 0x3005, 0x3007, 0x3012, 0x3013,
  0x3016, 0x3019, 0x301C, 0x301D, 0x301F, 0x301F, 0x303B, 0x303D,
  0x3041, 0x3095, 0x309D, 0x309E, 0x30A1, 0x30FA, 0x30FC, 0x30FE,
  0x3200, 0x4DBF, 0xF900, 0xFAFF, 0x1F100, 0x1F100, 0x20000, 0x2FA1F,
];

function inPairRanges(ranges: readonly number[], codePoint: number): boolean {
  let low = 0;
  let high = ranges.length / 2 - 1;
  while (low <= high) {
    const middle = (low + high) >> 1;
    if (codePoint < ranges[middle * 2]!) high = middle - 1;
    else if (codePoint > ranges[middle * 2 + 1]!) low = middle + 1;
    else return true;
  }
  return false;
}

/** Inclusive code point ranges, as pairs, measured single in every face:
 * ASCII, Latin-1 and the Latin letters and signs beyond it, and half-width
 * kana. */
const BALANCED_RUN_SPACING_SINGLE: readonly number[] = [
  0x0020, 0x024F, 0x1E00, 0x1EFF, 0x2013, 0x2013, 0x2022, 0x2022,
  0x2039, 0x203A, 0x20AC, 0x20AC, 0x2122, 0x2122, 0xFF60, 0xFF9F,
];

/** Class of a code point under {@link WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH}
 * and {@link WORD_BALANCED_LINES_AND_CHARS_GRID_DELTA}: `double` in every
 * face, `em-glyph` double only in a face whose kana are one em wide and
 * where its own glyph is one em wide, `single` in every face; undefined for
 * a code point outside the measured inventory. */
export function wordBalancedRunSpacingClass(codePoint: number): 'double' | 'em-glyph' | 'single' | undefined {
  if (inPairRanges(BALANCED_RUN_SPACING_ALWAYS_DOUBLE, codePoint)) return 'double';
  if (inPairRanges(BALANCED_RUN_SPACING_EM_GLYPH_DOUBLE, codePoint)) return 'em-glyph';
  if (inPairRanges(BALANCED_RUN_SPACING_SINGLE, codePoint)) return 'single';
  return undefined;
}

/** Whether `advancePt` is one em of `fontSizePt` within
 * {@link WORD_BALANCED_RUN_SPACING_EM_TOLERANCE}. */
export function wordBalancedRunSpacingEmWide(advancePt: number, fontSizePt: number): boolean {
  return fontSizePt > 0 && Number.isFinite(advancePt)
    && Math.abs(advancePt - fontSizePt) <= fontSizePt * WORD_BALANCED_RUN_SPACING_EM_TOLERANCE;
}

export const WORD_LATIN_INTERWORD_XAVG_FLOOR = defineCompatibilityRule({
  id: 'word-latin-interword-xavg-floor',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'latin-space-os2-xavg-one-twip-matrix',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'For left-aligned homogeneous Latin words using one U+0020 separator and characterSpacingControl=compressPunctuation, Word reduces each natural inter-word space only as far as half the selected static face\'s positive OS/2 xAvgCharWidth. First-fit and beta-origin controls varied only U+0020 hmtx, then only xAvg, with fixed outlines and non-space advances at 8/11/16pt; a distinct Carlito outline provided a counterexample where natural U+0020 was narrower than the floor. Two-gap controls showed equal required-deficit allocation. A one-twip linesAndChars control preserved the xAvg-dependent deficit while moving both control and natural boundaries by the separate character-grid pitch. [MS-OE376] §2.1.472 documents lineWrapLikeWord6 as an explicit uncompressed-fit override. snapToChars remains outside the observed scope. The spaces give way on a linesAndChars grid with and without balanceSingleByteDoubleByteWidth: Windows controls of a Latin line with ten spaces in mode 14 (12pt Times New Roman, charSpace 0, words in one or several runs, with and without a `.` or `,`, left and justified, overflow in steps of 1pt) keep the same words as without a grid, up to 5.6pt of overflow and up to 8.6pt with a mark, at the same positions. A charSpace other than 0 without balanceSingleByteDoubleByteWidth is not measured on Latin lines and stays out of the floor, as on mixed ones. Windows Word (Microsoft 365, ExportAsFixedFormat) controls of one 16pt bold Times New Roman line with w:kern 28 at text widths 470/467.8/467pt, jc left/center/right/both, compatibility modes 11 and 15 with and without lineWrapLikeWord6 (48 cases): in mode 11 lines of every alignment compress alike, with or without lineWrapLikeWord6 and despite the explicit kerning threshold (the 470pt line fits, the narrower ones do not, as the floor predicts); mode-15 lines with the kerning threshold keep natural spaces with or without lineWrapLikeWord6. Whether a document gives way at all is decided by WORD_LATIN_LINE_END_ROOM; the Windows controls here come from a Japanese installation, which always does. So below mode 15 and with an omitted mode neither lineWrapLikeWord6 nor the kerning threshold gates the floor (lineWrapLikeWord6 measured in mode 11 and omitted, kerning in modes 11, 14 and omitted). Enabled OpenType features do not gate it either (modes 11, 12, 14 and omitted, with and without ligatures). Nor does the alignment: 9pt Windows controls in mode 14, Times New Roman and Arial, left, centered, right, both and distribute, keep the same words, and both does so in modes 11, 12 and omitted at 11pt; in table cells of modes 12, 14 and omitted the spaces give the same room. A line may mix sizes, faces, weights and styles, a word may change its face within, and a space may be a run of its own: every space gives up its own room over the floor of its own face and size, each of two or more consecutive spaces too, also where a run seam with other formatting parts them (modes 14 and omitted; the kinds of line are listed below). With balanceSingleByteDoubleByteWidth two or more consecutive spaces are half a cell each (WORD_BALANCED_SPACE_CELL) and give nothing, while the single spaces beside them do: Windows controls of an English paragraph with two spaces after each full stop (modes 12, 14 and omitted, left and both, regular and with a bold seam, Times New Roman and Century, 20 widths each) break as if only the single spaces gave way. Typographic quotation marks and an ellipsis are such text too. An omitted mode behaves as mode 14: Windows Word (Microsoft 365) controls of a left-aligned 9pt sentence whose right indent grows by 1pt, from 1pt of room to 13pt of overflow at a Times New Roman `1.414,` after 19 gaps and an Arial `ratio` after 16 gaps, keep the same words at the same positions with the mode omitted, omitted with lineWrapLikeWord6, omitted with OpenType features and 14; both words stay up to 8pt of overflow. Where the spaces cannot take the overflow, a final mark that may hang (ECMA-376 §17.3.1.21) hangs and the spaces take the rest: `1.414,` stays at 9 and 10pt of overflow, its comma about 2.1pt past the limit, and leaves at 11pt, beyond the room of the spaces and the comma together. A mark that ends the paragraph does not hang on a line with such spaces: in Windows controls of an 11pt line with seven gaps (Arial and Times New Roman, `1.414,` and a word with a full stop, modes 14 and omitted) the word stays only while the spaces alone take the overflow, also where they have no room at all, while the same word with text after it stays for one further mark advance; `1.414,` in Arial does the same in modes 11 and 12, and under characterSpacingControl=doNotCompress the final mark hangs. A space after that mark does not change this; before a manual line break the mark hangs. A final mark followed by an object, or after a single word, is unmeasured and keeps the extension. With w:kern (omitted mode) the room is counted per gap: the pair of a space and the glyph after it (WORD_KERNED_SPACE_PAIRS) narrows that space, so the three spaces before an `A`, which it leaves at or near the floor, keep their advance while every other space gives up the same amount; the pair of a letter and the space after it narrows the letter and leaves that space its whole room. Gaps of different room give up neither equal nor proportional amounts: those with the most room give way first, until all have the same room left, and then all by the same amount. Windows controls in mode 14 and with an omitted mode (lines mixing 12 and 24pt, two faces or two weights, and w:kern lines at 20pt whose pairs narrow the space before a T, V, W or Y part of the way) lie within 0.06 to 0.08pt rms of that, against 0.10 to 0.13pt for proportional and 0.14 to 0.20pt for equal amounts. A line gives way for the word that crosses its end only: the text before the space of that word must fit at its natural width. Windows controls at 12pt (MS Mincho and Times New Roman, modes 12 and 14, left and justified, Latin lines and lines that begin with ideographs, 4 to 12 spaces, none, two or five 、, the band 1pt narrower at each step, 5,907 lines) stop at the smaller of the room of spaces and marks together and the width of the last space and word: twelve MS Mincho spaces keep `a` up to 12pt of overflow, `of` up to 18pt and `wind` up to 30pt, and `a of` stops where `of` does. With balanceSingleByteDoubleByteWidth the floor is a quarter em whatever the face, half of the half-em cell that ECMA-376 §17.15.3.3 gives a single-byte character: in the issue #1837 Windows controls (mode 14, useFELayout and balanceSingleByteDoubleByteWidth on, 11pt, three and four gaps, bands in steps of 0.5pt, no grid, a lines grid and a linesAndChars grid of charSpace 0) Arial stays up to 0.7pt of overflow over three gaps and 1.2pt over four, where half its xAvgCharWidth would allow 1.9pt and 2.5pt, Century up to 0.6pt and 0.7pt (1.5pt and 2.0pt), Verdana up to 4.4pt over four gaps (4.3pt), and Times New Roman and Georgia, whose space is not wider than a quarter em, never compress; Word for Mac breaks 8pt and 9pt Arial controls with the same settings at the same floor. The rest of the line does not stop it, but fixes spaces: Windows controls of one 11pt Arial sentence (modes 12, 14 and 14 with balanceSingleByteDoubleByteWidth, 53 kinds of line, 20 widths each in steps of 0.5pt) narrow only the spaces after the last tab, and none directly beside a tab, a picture, a formula or fitText; an anchor character, a right-to-left word, a symbol, a border and raised, lowered or reduced text change nothing for the spaces around them. A space in a run with w:spacing, w:w, vertAlign or small caps has the floor of its own cell: half the average width at its size and scale, and a quarter of the spacing, or half of it with balanceSingleByteDoubleByteWidth, which counts the spacing twice. The word stays up to the same step as here in every kind but the no-break spaces, which Word narrows like the others; they keep their width here, and in the lines with the flag where a right-to-left word widened the space beside it, which Word narrows again. The flag is the condition, not useFELayout: Windows controls at 9pt in Times New Roman, Arial and Verdana keep one floor with the flag, with and without useFELayout, in modes 11, 12, 14 and omitted, and the xAvgCharWidth floor with useFELayout alone. The face\'s own field decides, not the average of its lower-case letters: in 10.5pt Windows controls in mode 14 Calibri, Cambria, Candara, Constantia, Corbel and Noto Sans, whose fields (OS/2 version 3 and later, the mean of all glyphs) leave no room (half the field is wider than their space), never compress, while Times New Roman, Arial, Century, Verdana, Georgia and Consolas do. Not reproduced: a run whose eastAsia font is Times New Roman keeps the xAvgCharWidth floor, in Times New Roman and in Arial alike, and in the issue #1837 controls takes the whole charSpace of a character grid where every other run takes half of it, as if the flag were off for it; an absent eastAsia font, Arial or MS Mincho there does not do so. Mode 15 never compresses these lines, with or without a kerning threshold: Word for Mac 16.113 left-aligned body lines with compressPunctuation in Georgia, Times New Roman, Verdana, Arial and Trebuchet MS at 11pt and Georgia at 10 and 18pt (w:kern above the size, widths 0.25, 1 and 3pt either side of the natural width) break at the natural width, and in table cells without w:kern Word for Windows and for Mac refuse a Times New Roman word 5.9pt and an Arial word 3.4pt over at 9pt although the floor would leave 8.5 and 8.2pt; the Windows controls above leave both words at 1pt of overflow in modes 15 and 16 alike, and a later mode is taken with them. The one 467.8pt boundary case lies within 0.01pt per space of the floor computed from the macOS face (xAvgCharWidth 874); the Windows face is not available to resolve it.',
});

/** Floor of a U+0020 under {@link WORD_LATIN_INTERWORD_XAVG_FLOOR}, per unit of
 * font size. */
export function wordLatinSpaceFloorRatio(
  averageWidthRatio: number,
  balanceSingleByteDoubleByteWidth: boolean,
): number {
  return balanceSingleByteDoubleByteWidth ? 1 / 4 : averageWidthRatio / 2;
}

export const WORD_EAST_ASIAN_AUTO_SPACE = defineCompatibilityRule({
  id: 'word-east-asian-auto-space',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'east-asian-latin-autospace-1851-matrix',
    application: 'Microsoft Word',
    version: '16.0',
    platform: 'Windows (build 16.0.20430)',
  },
  description: 'ECMA-376 §17.3.1.2 autoSpaceDE and §17.3.1.3 autoSpaceDN (both on unless set false) ask for adjusted spacing between East Asian text and Latin text or numbers without an amount. Issue #1851 Windows controls (5376 single-line pairs: 14 adjacency strings, each flag on/off, MS Mincho+Century, Yu Mincho, MS PMincho+Times New Roman and MS Gothic+Arial at 10.5/20pt, no grid, lines and linesAndChars charSpace 0, modes 14/15 with doNotCompress/compressPunctuation) place a gap on both sides wherever a letter of the Han, Hiragana, Katakana (including half-width) or Hangul script meets a Latin letter (DE) or an ASCII digit (DN), identically in every mode, spacing control and grid; each flag governs its own class only. East Asian punctuation (、。「」), ASCII parentheses, symbols and punctuation, an authored U+0020 and full-width Latin letters are neutral; a Latin letter of an ascii/hAnsi font that is an East Asian face is spaced. Which letters count as Latin text: Windows controls (Word 16.0.20625, 140 characters between kana, ideographs, Hangul and 、, with and without w:hint="eastAsia", in ja-JP, ko-KR and zh-CN, ascii/hAnsi in Century, Times New Roman, Calibri, Arial or MS Mincho, 10.5pt, modes 14 and 15 alike) give the gap to every cased letter, Latin, Greek, Cyrillic or letterlike (µ μ α Ω Я ℓ ℕ U+212A U+212B) and to ª º ⁱ ⁿ, unless §17.3.2.26 gives the character the eastAsia font slot. So the hint takes it from Greek, Cyrillic, letterlike characters and ª º ⁱ ⁿ but not from µ, é or IPA letters, and from é, ā and IPA letters too in Chinese text; the face and the language have no part of their own. Uncased letters (ʰ ʔ ƻ ℵ, Hebrew, Arabic, Georgian), Roman numerals, circled digits, superscript digits and symbols are neutral with and without the hint. Text in a symbol font (Symbol, Wingdings; w:t and w:sym with codes F020-F0FF) takes no gap, its letters and digits included; what counts is the font of the slot that the character uses, and an ideograph or kana whose own slot names a symbol font (w:eastAsia="Symbol", ten documents) keeps the gap to its Latin or digit neighbours. The amount is half the average cell of the character before the gap, whichever side that is; the character after it does not count. Windows Word (Microsoft 365, Japanese) controls, 535 one-line paragraphs in each of 11 documents (modes 15, 14, 12 and omitted, doNotCompress and compressPunctuation, no grid, lines and linesAndChars charSpace 4096, with and without balanceSingleByteDoubleByteWidth; charSpace -1725 and 532 in a further set), show in every mode alike: after East Asian text a quarter of its size, in eleven faces; after Latin text half the OS/2 xAvgCharWidth of its face, letters and digits alike, bold text by the bold face (17 faces at 8, 10.5, 14 and 20pt; over the 16 whose table is at hand, of versions 1 to 4, 0.07pt rms, against 0.44pt for a quarter em and 0.58pt for the average of the lower-case letters by frequency, which is the field\'s definition up to version 2 only); after Latin text in a Far East face (eight faces), and under balanceSingleByteDoubleByteWidth after any Latin text, a quarter of its size. The size is the effective one, a superscript\'s reduced size included, times w:w (50, 150 and 200%); the character\'s w:spacing and its linesAndChars delta add a quarter of themselves (the spacing twice under the setting: WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH), and those of the character after the gap nothing. Library policy: only the field itself decides, read from the resource that paints; where the host does not tell it (a native face) the gap after Latin text is a quarter em, because no measured stand-in holds for every face. Not reproduced: a run whose eastAsia font is Times New Roman has no gap on either side in any mode, with or without the setting, while thirteen other names (Latin, symbol and missing fonts among them) and Times New Roman in docDefaults alone keep it. The gap exists only between partners on one line: wrapped lines never start with it, and a left-aligned line ends before a Latin word with less room left than the gap (2.16pt). Line fitting: mode-15 doNotCompress lines keep the natural gap (E-mail wrap sweep 70-99pt in 1pt steps, two face pairs, three grids, deficits up to 0.15pt PDF quantization); under the WORD_COMPRESSED_SPACE_LINE_FIT gate the gap shrinks with the line\'s U+0020 down to half its width, an eighth em there (accepted deficits up to 1.40pt, rejected from 1.55pt at 10.5pt after the 0.15pt export offset, within 0.12pt position quantization), each gap giving up the same share of its room, which the issue #1660 Mac fixed-cell controls with four U+0020 and one gap (92 widths, modes 14/15, one-twip mode-14 sweep) also reproduce; the gap keeps shrinking on a linesAndChars grid and with balanceSingleByteDoubleByteWidth (mode-14 linesAndChars charSpace 0 controls; a Word-exported linesAndChars document reaches 2.15pt gaps at 11pt), whose U+0020 keep that rule\'s grid and width-balance exclusions; mode-15 justified lines admit overflow with the gaps in the WORD_JUSTIFIED_INTERWORD_COMPRESSION family (every admitted line and every rejected next character of six measured lines agree; without the gaps none would be admitted), and a final ideograph of a run is admitted by the same comparison as a whole unit, while the unit of a Latin word ends at its gap seam. A stretched line (both/distribute) widens the gaps up to twice their width, half an em there, before it opens the boundaries between ideographs (WORD_JUSTIFIED_STRETCH_ORDER). Limits: snapToChars grids allocate whole cells by script block (WORD_SNAP_TO_CHARS_SCRIPT_BLOCK_ALLOCATION) and apply no gap; vertical and right-to-left text and the amount after Latin letters outside ASCII follow the same rule unmeasured; a positive authored character pitch keeps the gap at its natural width (WORD_AUTHORED_CHARACTER_SPACING_PITCH_PRIORITY). A ruby base (§17.3.3.25) is spaced inside itself only: vert4 (Windows Word 16.0.20625, MS Mincho 10.5pt, lrTb and tbRl) bases 東A and AB東 under 5pt guides of 1 and 9 letters put the quarter-em gap between their East Asian and Latin letters inside the ruby cell (the cell still advancing by its guide), and none between the cell and the East Asian text after or before it.',
});

/** Gap of {@link WORD_EAST_ASIAN_AUTO_SPACE} after a character of `sizePt`
 * points (effective size, times its w:w): half of `averageWidthRatio`, the
 * OS/2 xAvgCharWidth of a Latin face per em, or a quarter em without one; plus
 * a quarter of the pitch the run and the grid add to the character. */
export function wordEastAsianAutoSpacePt(
  sizePt: number,
  pitchPt = 0,
  averageWidthRatio = 1 / 2,
): number {
  // Under extreme condensation the character itself floors at a zero advance
  // (WORD_CONDENSED_SPACING_ADVANCE_FLOOR); the gap never moves the pen
  // backwards either.
  return Math.max(0, (sizePt * averageWidthRatio) / 2 + pitchPt / 4);
}

/** Narrowest a {@link WORD_EAST_ASIAN_AUTO_SPACE} gap of `naturalPt` becomes
 * under {@link WORD_COMPRESSED_SPACE_LINE_FIT}. */
export function wordCompressedAutoSpaceFloorPt(naturalPt: number): number {
  return naturalPt / 2;
}

/** Widest a {@link WORD_EAST_ASIAN_AUTO_SPACE} gap grows under justification
 * before the remaining slack reaches the ordinary opportunities. */
export function wordEastAsianAutoSpaceJustifiedMaximumPt(naturalPt: number): number {
  return naturalPt * 2;
}

export const WORD_COMPRESSED_SPACE_LINE_FIT = defineCompatibilityRule({
  id: 'word-compressed-space-line-fit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'mixed-script-space-fit-1660-matrix',
    application: 'Microsoft Word',
    version: '16.113.3',
    platform: 'macOS 27.0',
  },
  description: 'Issue #1660 controls (1773 Word-exported fixed-cell lines: 576 coarse, 595 fine one-twip, 602 hypothesis-targeted) establish U+0020 fitting on lines mixing East Asian and Latin text, which WORD_LATIN_INTERWORD_XAVG_FLOOR (homogeneous Latin lines, unchanged) never compresses. In compatibility modes 12 and 14 with characterSpacingControl compressPunctuation or compressPunctuationAndJapaneseKana, every U+0020 on such a line shrinks by the same amount (single, consecutive and source-run-split spaces alike) while ideographs, kana and other glyphs keep their natural advances; enableOpenTypeFeatures and explicit w:kern thresholds do not gate it, and left, both and distribute alignment behave alike. Each space keeps at least min(xAvgCharWidth / 2, font size / 4) of its own face: Arial and Times New Roman spaces follow half their OS/2 xAvgCharWidth, while BIZ UDGothic, Meiryo and Yu Gothic (xAvgCharWidth 0.84-0.96 em) and BIZ derivatives with only post.isFixedPitch or only the far-east code-page bits changed all stop at a quarter em, rejecting fixed-pitch, code-page and weighted-lowercase-average selectors. A candidate whose last character before trailing closing punctuation is East Asian is admitted only while its natural overflow, measured without that trailing punctuation, is at most half the font size: a final ideograph or half-width kana admits 0.5 em of overflow at 8.5/10.5/16 pt, a final kana followed by a full-width closing parenthesis keeps that limit before the parenthesis (which keeps half its cell at the line end), and a final Latin word only while the text before its space fits at its natural width (WORD_LATIN_INTERWORD_XAVG_FLOOR, measured there on mixed lines too). characterSpacingControl omitted or doNotCompress and compatibility mode 15 keep natural spaces on mixed lines; lineWrapLikeWord6 ([MS-OE376] §2.1.472) and an omitted compatibility mode are outside the projection. Mode-15 justified mixed lines follow WORD_MODE15_JUSTIFIED_SHARES. No control contains U+3000, whose line-end hanging (WORD_IDEOGRAPHIC_SPACE_LINE_END) this observation does not define, so paragraphs holding U+3000 are ineligible for this compression rule; formatting-only source seams are still normalized before ordinary fitting. Spaces of different faces or sizes keep the same room over their own floors, as in WORD_LATIN_INTERWORD_XAVG_FLOOR. The limit of half the font size holds for a character that follows another directly: after a U+0020 an ideograph stays, like a Latin word, while the text before that space fits. A Latin word that follows an ideograph directly stays only when its first letter is inside the line (WORD_LINE_END_PUNCTUATION_OVERHANG). A linesAndChars grid changes nothing but the pitch, which each space keeps over its floor: Windows controls on a grid of charSpace 1000 (mode 14, Japanese text with words, numbers and spaces) give 305 of 379 lines this way and 186 if the spaces keep their width, and at charSpace 0 the space of a line of ideographs narrows as without a grid. WORD_LATIN_LINE_END_ROOM does not decide these mixed lines: their spaces give way in every document, on a grid too, with or without an East Asian default font; an English installation is not measured for one without. With balanceSingleByteDoubleByteWidth the same holds with other rooms: a U+0020 of WORD_BALANCED_SPACE_CELL gives nothing, one between Latin letters goes down to a quarter em, and the marks take the rest (Windows controls at 10pt, mode 14, spaces beside ideographs, between Latin words, beside brackets and automatic gaps, 582 lines, all reproduced). Automatic East Asian/Latin gaps (WORD_EAST_ASIAN_AUTO_SPACE) on a line without marks shrink with its spaces down to an eighth em, every gap giving up the same share of its room; on a line with marks they give way last. The marks of such a line give way after its spaces, in the order of WORD_LINE_END_PUNCTUATION_OVERHANG; only where the marks are compressed unconditionally (WORD_JAPANESE_PUNCTUATION_COMPRESSION_CELL) does such a mark keep natural fitting, paragraph-wide and read on the joined text. A closing mark that would hang past the band (§17.3.1.21) stays inside where these gaps can take its whole overflow (WORD_JUSTIFIED_HANGING_MARK_OUTSIDE_BAND). Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

/** Document gate of {@link WORD_COMPRESSED_SPACE_LINE_FIT}: an authored
 * compatibility mode below 15 (12 and 14 measured) with a compressing
 * characterSpacingControl. The line breaker further restricts it to lines
 * holding East Asian text. */
export function wordCompressedSpaceLineFitApplies(
  compat: Pick<DocxCompatProfile, 'compressedSpaceLineFitMode'>,
  characterSpacingControl: string | undefined,
): boolean {
  return compat.compressedSpaceLineFitMode
    && (characterSpacingControl === 'compressPunctuation'
      || characterSpacingControl === 'compressPunctuationAndJapaneseKana');
}

/** Per-space minimum advance of {@link WORD_COMPRESSED_SPACE_LINE_FIT}, in the
 * caller's unit. */
export function wordCompressedSpaceFloor(fontSize: number, averageWidthRatio: number): number {
  return Math.min((fontSize * averageWidthRatio) / 2, fontSize / 4);
}

/** Natural-overflow limit of {@link WORD_COMPRESSED_SPACE_LINE_FIT} for a
 * candidate ending (before trailing closing punctuation) in an East Asian
 * character; undefined means no limit beyond the space floors. */
export function wordCompressedSpaceEastAsianOverflowLimit(
  lastCharacterIsEastAsian: boolean,
  fontSize: number,
): number | undefined {
  return lastCharacterIsEastAsian ? fontSize / 2 : undefined;
}

export const WORD_IDEOGRAPHIC_SPACE_LINE_END = defineCompatibilityRule({
  id: 'word-ideographic-space-line-end',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'final-spaces-r1',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'With w:wordWrap on (§17.3.1.45, the default) every U+3000 at the end of a line stays on that line, past its edge where it does not fit: one or many, after Japanese text, 。 or Latin text, inside a paragraph, before a line break and at the end of the paragraph, in the same run or further ones. None counts in the alignment, and a paragraph of U+3000 alone is one line. ECMA-376 does not say so. Evidence: Windows Word 16.0.20625 controls (6 documents of about 320 paragraphs: modes 15 and 14; no character grid, and linesAndChars with charSpace 3686, with and without balanceSingleByteDoubleByteWidth; MS Mincho 10.5pt) with 1, 2, 3 and 9 U+3000 and a line from 1pt wider than the content down to 5pt narrower than the text without them, in steps from 0.1pt, left, right, centred, justified and distributed, in the body and in table cells: the line count and the start of the text follow the text without its U+3000 in all 1926. With w:wordWrap="0" a U+3000 is a cell like any other: it takes its width, counts in the alignment, and goes to the next line where it does not fit, a single one on a full line too. Evidence: 400 paragraphs of the same Word with wordWrap off beside the same 400 with it on (modes 15 and 14, with and without the grid, 1 to 20 U+3000, in the places above); 382 of the 400 are laid out as Word does, and in the other 18, with 9 or 20 U+3000 in mode 14 or a justified line, Word narrows them by about a twentieth to hold one more on a line, which is not modelled. Word for Mac 16.111.1 was seen to move two or more U+3000 at a paragraph end to lines of their own; Windows is followed.',
});

/** The share of the grid's charSpace a segment is set in under
 * {@link WORD_BALANCED_LINES_AND_CHARS_GRID_DELTA} before its clusters of
 * the other class are adjusted (retainBalancedRunSpacing): the whole for
 * East Asian text, half for spaces, ASCII and the other Latin, Greek and
 * Cyrillic text of the high-ANSI slot. Undefined, the grid's own pitch, for
 * complex-script text and for what else the high-ANSI slot may hold. */
export function wordBalancedLinesAndCharsGridDeltaFactor(
  text: string,
  script: 'ascii' | 'highAnsi' | 'eastAsia' | 'complexScript',
): 0.5 | 1 | undefined {
  if (script === 'complexScript') return undefined;
  if (/^ +$/u.test(text)) return 0.5;
  if (script === 'eastAsia') return 1;
  return [...text].every((character) => {
    const codePoint = character.codePointAt(0)!;
    return codePoint < 0x0590 || wordBalancedRunSpacingClass(codePoint) !== undefined
      || (codePoint >= 0x2010 && codePoint <= 0x2027);
  }) ? 0.5 : undefined;
}

/** Compatibility projection governed by
 * {@link WORD_JAPANESE_PUNCTUATION_COMPRESSION_CELL}. */
export function wordJapanesePunctuationRetainedExtentPt(input: Readonly<{
  punctuationAdvancePt: number;
  punctuationInkEndPt: number;
  ideographicCellAdvancePt: number;
}>): number {
  const advancePt = Math.max(0, input.punctuationAdvancePt);
  const cellAdvancePt = Math.max(0, input.ideographicCellAdvancePt);
  if (advancePt < cellAdvancePt) return advancePt;
  return Math.min(
    advancePt,
    Math.max(
      0,
      input.punctuationInkEndPt,
      cellAdvancePt / 2,
    ),
  );
}

/** Compatibility projection governed by
 * {@link WORD_AUTHORED_CHARACTER_SPACING_PITCH_PRIORITY}. */
export function wordDocumentCharacterCompressionApplies(
  authoredCharacterSpacingPt: number | undefined,
): boolean {
  return authoredCharacterSpacingPt === undefined || authoredCharacterSpacingPt <= 0;
}

/** Compatibility projection governed by {@link WORD_SOURCE_RUN_SPACE_SEQUENCE}. */
export function wordSourceRunSpaceContinuesSequence(
  previousText: string,
  currentText: string,
): boolean {
  return previousText.endsWith(' ') && currentText.startsWith(' ');
}

const WORD_OVERFLOW_PUNCTUATION = {
  ja: new Set([...',.’”、。」』】），．］｝｡､']),
  zhHans: new Set([...`!%),.:;>?]}¢°·ˇ’”‰′″℃∶、。〃〉》」』】〗〕〞﹚﹜﹞！＂％＇），．：；？］｝￠`]),
  zhHant: new Set([...`!),.:;?]}’”′、。〉》」』】〕〞﹚﹜﹞！），．：；？］｝`]),
  ko: new Set([...`!%),.:;?]}¢°’”′″℃〉》」』】〕！％），．：；？］｝￠`]),
} as const;
const ALL_WORD_OVERFLOW_PUNCTUATION = new Set([
  ...WORD_OVERFLOW_PUNCTUATION.ja,
  ...WORD_OVERFLOW_PUNCTUATION.zhHans,
  ...WORD_OVERFLOW_PUNCTUATION.zhHant,
  ...WORD_OVERFLOW_PUNCTUATION.ko,
]);
const LATIN_WORD_OVERFLOW_PUNCTUATION = new Set(['.', ',']);

/** Registered CJK punctuation authority. 'one'/'none' retain the established
 * measured policy; undefined preserves unmeasured legacy overflow behavior.
 * 'one-from-fitting-prefix' is the approved Japanese pre15 paragraph-OFF
 * body class: the same one-mark refusal plus an actually fitting unextended
 * prefix. It does not normalize document-OFF or other legacy callers. */
export type CjkClosingMarkHang = 'one' | 'none' | 'one-from-fitting-prefix';

/** The policy for a paragraph in the measured class (see
 * StoryContext.closingMarkHangAdmitted in layout-context.ts) with a measured
 * alignment, 'none' throughout where `neverHangs` (a table cell or a text
 * box); `undefined` keeps the unmeasured overflowPunct behaviour. `start`
 * is the Strict spelling of `left` and `justify` that of `both` (§17.18.44);
 * the class is left-to-right only, where they coincide. */
export function wordCjkClosingMarkHang(
  alignment: string | null | undefined,
  measuredScope: boolean,
  neverHangs = false,
  paragraphKinsokuOff = false,
  hangProfile: DocxCompatProfile['cjkClosingMarkHangProfile'] = 'earlier',
  documentKinsokuEnabled = true,
  boundedJapaneseParagraphOff = false,
  snapToCharsGrid = false,
): CjkClosingMarkHang | undefined {
  if (!measuredScope) return undefined;
  // Registered word-paragraph-off-japanese-line-edges: the approved mode15
  // OFF body class permits the head but grants no punctuation extension.
  // Pre15 one-mark admission and existing Kashida/Thai none remain separate.
  if (boundedJapaneseParagraphOff && paragraphKinsokuOff && documentKinsokuEnabled) {
    if (hangProfile === 'mode15') return 'none';
    if (hangProfile === 'earlier'
      && (alignment === 'left' || alignment === 'both' || alignment === 'justify' || alignment === 'distribute')) {
      return 'one-from-fitting-prefix';
    }
  }
  // §17.3.1.16 defines forbidden line edges, not this Office-version switch.
  // Observed ON controls: unset/11/12/14 hang one mark for nonjustified LTR
  // text; 15 pushes it with its preceding character. Center/right (Strict end)
  // and horizontal table cells were independently measured in those profiles.
  // Explicit punctuation-compression on/off does not select this rule.
  // Outside the separately admitted Japanese OFF class above, other modes,
  // document-off and paragraph-off retain their exact old hanging policy.
  const measuredOnProfile = hangProfile !== 'unmeasured';
  // On a snapToChars grid mode 15 hangs one mark in every alignment.
  if (snapToCharsGrid && hangProfile === 'mode15' && documentKinsokuEnabled && !paragraphKinsokuOff) {
    return neverHangs ? 'none' : 'one';
  }
  if (documentKinsokuEnabled && !paragraphKinsokuOff && measuredOnProfile
    && (alignment === 'left' || alignment === 'start' || alignment === 'center'
      || alignment === 'right' || alignment === 'end')) {
    return neverHangs || hangProfile === 'mode15' ? 'none' : 'one';
  }
  switch (alignment) {
    case 'lowKashida':
    case 'mediumKashida':
    case 'highKashida':
    case 'thaiDistribute':
      return 'none';
    case 'left':
    case 'start':
    case 'both':
    case 'justify':
    case 'distribute':
      // A table cell never hangs the mark (blk-0898-cjk-kincell), nor does a
      // text box.
      return neverHangs ? 'none' : 'one';
    default:
      return undefined;
  }
}

/** Whether {@link WORD_JUSTIFICATION_PUNCTUATION_HANG} refuses to hang `mark`
 * given the character after it (`next` yields it on demand: undefined when
 * nothing, or no text, follows). 'none' refuses every mark of horizontal
 * text; the one-mark limit judges only a CJK mark, and reads `next` only
 * when it needs it. */
export function wordCjkClosingMarkHangRefused(
  policy: CjkClosingMarkHang | undefined,
  mark: string,
  next: () => string | undefined,
  kinsoku: Readonly<{ enabled: boolean; lineStartForbidden: ReadonlySet<number> }>,
  verticalRun: boolean,
): boolean {
  if (policy === undefined || verticalRun) return false;
  if (policy === 'none') return true;
  if (!isCjkBreakChar(mark.codePointAt(0)!)) return false;
  if (!kinsoku.enabled) return false;
  const following = next();
  return following !== undefined && kinsoku.lineStartForbidden.has(following.codePointAt(0)!);
}

/** ECMA-376 §17.3.1.21 as the line breaker receives it: off, on, on with a
 * Latin `.` / `,` kept inside the text limit after a Latin letter or a digit
 * ({@link WORD_LATIN_LINE_END_MARKS_MODE15}), or after anything but East Asian
 * text ({@link WORD_LATIN_LINE_END_ROOM}). */
export type OverflowPunctuation = boolean | 'latin-marks-inside' | 'east-asian-text-only';

/** The paragraph's {@link OverflowPunctuation}. `measuredScope` is the class
 * the controls of {@link WORD_LATIN_LINE_END_MARKS_MODE15} cover: an ordinary
 * left-to-right paragraph of an admitted story position in a horizontal,
 * grid-free section. Outside it, and for every alignment the controls did
 * not measure, the earlier behaviour stays. */
export function wordOverflowPunctuation(
  enabled: boolean,
  alignment: string | null | undefined,
  measuredScope: boolean,
  insideTableCell: boolean,
  latinLineEndMarksInside: 'everywhere' | 'paragraphs' | 'cells' | 'none',
): OverflowPunctuation {
  if (enabled && latinLineEndMarksInside === 'everywhere') return 'east-asian-text-only';
  if (!enabled || !measuredScope || latinLineEndMarksInside === 'none') return enabled;
  const leftAligned = alignment == null || alignment === 'left' || alignment === 'start';
  // A table cell: left only, in modes 14 to 16. Outside a cell: left, center
  // and right, in modes 15 and 16.
  const inside = insideTableCell
    ? leftAligned
    : latinLineEndMarksInside === 'paragraphs'
      && (leftAligned || alignment === 'center' || alignment === 'right' || alignment === 'end');
  return inside ? 'latin-marks-inside' : true;
}

const LATIN_LETTER_OR_DIGIT = /^(?:[0-9]|(?=\p{L})\p{Script=Latin})$/u;

/** Whether `character` is refused the extension by
 * {@link WORD_LATIN_LINE_END_MARKS_MODE15}: a `.` or `,` that ends Latin
 * text or a number. The text the mark ends decides, by the character before
 * it (taken across runs), not the font slot or the language of the mark's
 * run: a Hebrew word or East Asian text may set its `.` from the same slot,
 * and the controls keep the mark inside for Latin text tagged with an East
 * Asian language. A mark after anything but a Latin letter or an ASCII digit, and a
 * mark of a right-to-left run (§17.3.2.30, passed as no previous character),
 * is left to {@link WORD_JUSTIFICATION_PUNCTUATION_HANG}. */
export function wordLatinLineEndMarkStaysInside(
  overflowPunct: OverflowPunctuation,
  character: string,
  previousCharacter: string | undefined,
): boolean {
  if (typeof overflowPunct === 'boolean' || previousCharacter === undefined
    || !LATIN_WORD_OVERFLOW_PUNCTUATION.has(character)) return false;
  return overflowPunct === 'latin-marks-inside' ? LATIN_LETTER_OR_DIGIT.test(previousCharacter)
    : !isCjkBreakChar(previousCharacter.codePointAt(0)!);
}

/** The last character of `text`, as string iteration delimits it. */
export function lastCharacterOf(text: string): string | undefined {
  if (text.length === 0) return undefined;
  const unit = text.charCodeAt(text.length - 1);
  const paired = unit >= 0xdc00 && unit <= 0xdfff && text.length > 1
    && text.charCodeAt(text.length - 2) >= 0xd800 && text.charCodeAt(text.length - 2) <= 0xdbff;
  return text.slice(paired ? -2 : -1);
}

export const RTL_PRIMARY_SUBTAGS = new Set([
  'ar', 'fa', 'ur', 'he', 'iw', 'yi', 'ji', 'ps', 'sd', 'ug', 'dv', 'syr', 'ckb',
]);

/** Languages in Hebrew script, whose digits stay European numbers in
 * right-to-left text (WORD_RTL_DIGITS). */
export const HEBREW_SCRIPT_SUBTAGS = new Set(['he', 'iw', 'yi', 'ji']);

/** ECMA-376 leaves the order and the font of European digits in w:rtl runs
 * (§17.3.2.30) to the bidirectional algorithm and to the consumer. */
export const WORD_RTL_DIGITS = defineCompatibilityRule({
  id: 'word-rtl-digits',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-rtl-digits',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'European digits of a w:rtl run follow its w:lang/@w:bidi and the last letter before them in the isolate of the run (WORD_RUN_DIRECTION_ISOLATE). Arabic (ar-SA, ur-PK, no language): after an Arabic letter or none they are Arabic numbers, so that 1/2/2020 and +81 (3) 12-34 run from right to left number by number, while a full stop between digits joins them (12.5); after a Hebrew letter they are European numbers; after a Latin letter they belong to it, further numbers after spaces included (abc 10% -5 +5). A slash never joins two numbers, of Arabic-Indic digits neither. The numbers take the ascii font slot, except after a Latin letter, and every other character the complex-script slot, both in w:szCs with w:bCs and w:iCs. A line does not break at the slash of a date. Hebrew (he-IL): they are European numbers, the date keeps its order and all characters take the complex-script slot. Another language (en-US, ja-JP): as Arabic, but a slash joins (1/2/2020 keeps its order, 12-34 does not). A w:cs run without w:rtl keeps the complex-script slot and plain UAX #9 order. Windows Word controls, modes 14 and 15 with equal results, four fonts in the four slots. Not reproduced: Persian (fa-IR) keeps 12-34 in order and draws a percent or dollar sign with its number, as if its letters were of class R; a malformed tag (ae-AR) parts the date like Arabic, here it joins like en-US.',
});

/** Whether a Chinese language tag, in lower case, names Traditional Chinese. */
export function wordIsTraditionalChinese(language: string): boolean {
  return /(?:^|-)(?:tw|hk|mo)(?:-|$)|hant/u.test(language);
}

/** Compatibility projection governed by
 * {@link WORD_OVERFLOW_PUNCTUATION_LANGUAGE_SETS}. */
export function wordIsOverflowPunctuation(
  character: string,
  language: string | undefined,
  parentRunHasEastAsianText = false,
  parentRunHasLatinText = false,
  parentRunHasComplexScriptText = false,
  bidiLanguage?: string,
): boolean {
  const normalized = language?.toLowerCase();
  if (normalized?.startsWith('ja')) return WORD_OVERFLOW_PUNCTUATION.ja.has(character);
  if (normalized?.startsWith('ko')) return WORD_OVERFLOW_PUNCTUATION.ko.has(character);
  if (normalized?.startsWith('zh')) {
    return (wordIsTraditionalChinese(normalized)
      ? WORD_OVERFLOW_PUNCTUATION.zhHant
      : WORD_OVERFLOW_PUNCTUATION.zhHans).has(character);
  }
  // ECMA-376 §17.3.1.21 is script-neutral. Although [MS-OE376] §2.1.56
  // describes Word's concrete sets as CJK-language behavior, Office-produced
  // boundary controls hang `.` and `,` in Latin parent runs; 9/14pt Calibri
  // and Arial counterexamples wrap `)` and `}` at the normal measured advance
  // boundary. Complex-script production controls with an absent bidi tag
  // hang `.`, `:`, `)` and `>`; an explicit RTL-primary tag such as
  // `ar-SA` is the counterexample. A CJK run carrying an inherited
  // non-CJK language also uses the union, because its actual script route is
  // more authoritative than that inherited language.
  const bidiPrimary = bidiLanguage?.split('-')[0].toLowerCase();
  const explicitRtlBidi = bidiPrimary != null && RTL_PRIMARY_SUBTAGS.has(bidiPrimary);
  const observedComplexFallback = parentRunHasComplexScriptText && !explicitRtlBidi;
  if (parentRunHasEastAsianText || observedComplexFallback) {
    return ALL_WORD_OVERFLOW_PUNCTUATION.has(character);
  }
  return parentRunHasLatinText && LATIN_WORD_OVERFLOW_PUNCTUATION.has(character);
}

export const WORD_RUBY_LINE_HEIGHT = defineCompatibilityRule({
  id: 'word-ruby-line-height',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'ruby-lines-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.3.25 puts the guide text above its base and does not say how high the lines of the paragraph become. A guide raises only the line that holds it (WORD_RUBY_LINE_ASCENT); the other lines keep the height of a paragraph without ruby. The raised line takes the line spacing as a text line does: an automatic multiple multiplies it off the grid, an atLeast minimum is a floor with its space above the line, an exact height stays. On a line grid it takes whole cells, or the authored spacing where that is more, and its box stands in the middle of them; a guide that fits its cell adds none. Windows Word controls in modes 14 and 15, which agree: five lines of 10.5pt MS Mincho, ruby on the third, guides of 5pt raised 9 and 20pt and of 10.5pt raised 10pt, no spacing, automatic 1.15 and 1.5, exact 20pt and atLeast 20pt, no grid and 18pt lines and linesAndChars grids (90 paragraphs, one per case). LibreOffice raises the one line too, off a grid and by whole cells on one (headless PDF exports of eight paragraphs on each); an automatic multiple does not count the guide there, which is not followed.',
});

export const WORD_FIT_TEXT_INTER_CHARACTER_EXPANSION = defineCompatibilityRule({
  id: 'word-fit-text-inter-character-expansion',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/fit-text.test.ts#distributes (val − Σnatural)/(n−1) as the inter-character gap, no trailing gap',
  },
  description: 'Expand a multi-character fitText region to its authored width by distributing the residual evenly across interior character gaps. Evidence (observed Office behaviour): Word PDF of a corpus document in PR #918; [MS-OI29500] §2.1.78(d) supports ignoring authored spacing, not the even-gap formula. A region whose natural width (with w:w) exceeds w:val is compressed instead, as ECMA-376 §17.3.2.14 decreases the size of each character: every glyph is scaled horizontally by w:val / natural on top of its w:w, with no gap and no padding. Evidence: public specimen docx-038 section A (12 full-width 9 pt glyphs in two runs sharing one id, w:val = 8 characters), Word PDFs for Windows and Mac: the glyphs are drawn narrowed rather than overlapped (Mac content stream: horizontal scale 0.649 with about 0.075 pt of per-glyph tracking, pitch 5.99 pt; Windows: pitch 5.93 pt; both regions are 72 pt wide). Scaling by target / natural with zero tracking (0.667, pitch 6 pt) is the library approximation of that geometry; it differs from both exports by under 0.1 pt per glyph.',
});

export const WORD_FIT_TEXT_OMITTED_ID_LINKING = defineCompatibilityRule({
  id: 'word-fit-text-omitted-id-linking',
  evidence: {
    kind: 'microsoft-note',
    reference: '[MS-OI29500] §2.1.78(b)',
  },
  description: 'A fitText run without w:id takes id 0 and shares one fit region with contiguous fitText runs whose id is omitted or 0, where ECMA-376 §17.3.2.14 leaves an id-less run unlinked.',
});

export const WORD_CJK_BOTH_INTER_CHARACTER_EXPANSION = defineCompatibilityRule({
  id: 'word-cjk-both-inter-character-expansion',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/text-distribute.test.ts#§17.18.44: fills a wrapped pure-CJK line via inter-CJK pitch (expansion default)',
  },
  description: 'Treat inter-CJK boundaries as eligible inter-word gaps when expanding a non-final both-justified line; WORD_JUSTIFIED_STRETCH_ORDER gives their share beside spaces. Evidence (observed Office behaviour): Word PDF of a corpus document in PR #483; this departs from the literal ECMA-376 §17.18.44 both.',
});

export const WORD_THAI_DISTRIBUTE_CLUSTER_POLICY = defineCompatibilityRule({
  id: 'word-thai-distribute-cluster-policy',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/thai-distribute.test.ts#fills non-final lines to the right margin under thaiDistribute',
  },
  description: 'Expand non-final thaiDistribute lines at Thai grapheme-cluster boundaries while retaining a natural-width final line. Classification: normative, ECMA-376 §17.18.44 thaiDistribute (inter-character distribution); the natural-width final line is library policy (PR #978).',
});

export const WORD_THAI_DISTRIBUTE_PROPORTIONAL_SPREAD = defineCompatibilityRule({
  id: 'word-thai-distribute-proportional-spread',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898-cjk-thjust',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'Before compatibility mode 15 a thaiDistribute line that is justified (soft-wrapped, or ended by a manual break; a piece ended by a page or column break is unmeasured and keeps the equal spread) and holds Thai text but no CJK spreads its slack in proportion to advance: every Thai grapheme cluster and every space widens by the same fraction of its own advance, the last cluster of the line excepted, while Latin letters keep their advance (a Latin word widens only at its spaces). Final lines stay natural (word-thai-distribute-cluster-policy). Evidence: synthetic Windows Word 16.0.20527 controls blk-0898-cjk-thjust-modenone and blk-0898-cjk-thdfin-modenone, Tahoma 12pt Thai at the full 481.9pt width, with and without th-TH: spaced Thai phrases (J2), spaced Thai without above or below marks (J3), a Times New Roman label before spaced Thai (J1) and Latin words between Thai phrases (J5), and a space-free Thai line ended by a manual break (D10). The share of each cluster and space is its advance times one line factor (residual within 0.3pt per character, increments quantised to about 0.12pt); an equal share per cluster misses by up to 1.7pt per gap on the same lines, and the label and Latin letters stay within 0.05pt of their natural advance. Re-exported after Thai (th-TH) was added as an Office editing language (Thai proofing tools not installed), the same controls place every glyph at the same position (0.01pt), so the rule does not depend on that setting. Rendered against those PDFs, characters land within 1.1pt (before: 2.2-3.9pt, 19.2pt on the break-ended line; worst character per row J1/J2/J3/J5 1.7/1.8/1.0/1.7pt against 2.6/3.6/2.2/3.9pt, D5 1.1 against 2.4pt, D10 0.6 against 19.2pt, every excess over 1.1pt at a SARA AM). Limitation: Word also widens the seam before THAI CHARACTER SARA AM, which shapes as one cluster with its base here, so ำ and the characters after it can sit up to 1.8pt off. Weights are the retained cluster advances (a cluster continued across a formatting seam weighs its whole advance), so nothing is shaped again. Scope: the measured line class only, horizontal left-to-right lines of text runs holding Thai and printable ASCII (U+0020-U+007E), where Thai meets other text only at a U+0020 space, without character spacing, scaling, a character grid, fitText or ruby, and in a paragraph without bidi; every other line keeps the equal per-gap spread of word-thai-distribute-cluster-policy unchanged, because Word was not measured there: Thai directly against Latin letters, digits or punctuation, CJK (supplementary Han and fixed-pitch fitText regions included), Lao, Khmer, Myanmar and other scripts, tabs, inline objects, and lines whose gap cuts do not start a retained shaped cluster. Unchanged also: mode 15, where Latin letters widen too and the share is neither equal nor proportional (unpinned).',
});

export const WORD_NUMERIC_DECIMAL_TAB_INFERENCE = defineCompatibilityRule({
  id: 'word-numeric-decimal-tab-inference',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/decimal-tab-autoalign.test.ts#right-aligns numbers of different digit counts at the decimal tab',
  },
  description: 'Right-align an otherwise tab-less numeric paragraph at its leading decimal tab while leaving non-numeric and no-decimal-tab paragraphs unchanged. Classification: Microsoft-note derived, [MS-OI29500] §2.1.556(d): Word inserts an implicit tab in a table cell that has a single decimal tab stop (origin PR #555). Paragraphs outside table cells are not covered by that note; the evidence stays a regression test until the section is catalogued and the scope narrowed.',
});

export const WORD_NUMBERING_MARKER_OVERFLOW_TAB_ADVANCE = defineCompatibilityRule({
  id: 'word-numbering-marker-overflow-tab-advance',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/numbered-marker-tab-advance.test.ts#advances the body past the marker to the next tab stop, not onto indentLeft',
  },
  description: 'When a numbering marker overruns its hanging-indent budget, advance the body to the next reachable tab stop beyond the marker edge. Classification: normative, ECMA-376 §17.9.28 suff tab with §17.3.1.37 tab stops; Word PDF of a corpus document in PR #555.',
});

export const WORD_NUMBERING_SUFFIX_STOP_INSIDE_HANGING_INDENT = defineCompatibilityRule({
  id: 'word-numbering-suffix-stop-inside-hanging-indent',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'numbering-suffix-tab',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The suffix tab of a number that ends inside its hanging indent advances to the next custom tab stop before the indent, else to the indent, the custom stop §17.9.28 describes. With doNotUseIndentAsNumberingTabStop (ECMA-376 Part 4 §14.8.3.16) it advances to the next custom stop also past the indent, and without one to the next automatic stop, but not past the indent, a limit the section does not state. Compatibility mode 15 ignores the setting. Controls: 152 numbers with the setting on and off in modes 11, 14 and 15: hanging indents of 120 and 36 pt, stops of the level and the paragraph before, at and past the indent, stops cleared by the paragraph, left-to-right and right-to-left. DOC files Word saves carry the setting: Word PDFs of specimens docx-008 and docx-039 saved in the 97-2003 format start the text at the first automatic stop. Not measured: a right, centre or decimal stop, where the text starts at the stop instead of aligning to it.',
});

export const WORD_NUMBERING_SUFFIX_COINCIDENT_LIST_TAB = defineCompatibilityRule({
  id: 'word-numbering-suffix-coincident-list-tab',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/layout/numbering-marker.test.ts#keeps a suffix tab on the list stop coincident with the marker end',
  },
  description: 'For the tab synthesized by a numbering suffix, accept an authored numeric list tab coincident with the shaped marker end instead of advancing to the next automatic tab stop. Library policy, no Office measurement: coincident list-tab handling from PR #1080; no control.',
});

export const WORD_NUMBERING_HANGING_REGION_SUFFIX_BODY = defineCompatibilityRule({
  id: 'word-numbering-hanging-region-suffix-body',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-039-indent-resolution',
    application: 'Microsoft Word',
    version: 'Microsoft 365',
    platform: 'Windows and Mac (public corpus PDF exports)',
  },
  description: 'ECMA-376 §17.9.28 places the first-line body directly after the numbering marker for w:suff nothing, and after the marker and one space for w:suff space; only the tab suffix advances to a stop. Public specimen docx-039 section A (w:ind left equal to hanging, so the marker starts at the margin) shows Word on Windows and Mac starting that body inside the hanging region: "1." spans 70.8 to 78.4 pt, the suffix-space body starts at 80.9 pt and the suffix-nothing body follows the number directly, while the suffix-tab body and every continuation line start at the 191.3 pt left indent. The body never precedes the paragraph frame edge (the start indent; a negative start indent keeps the clamp at it), so it stays inside a column, table cell, text box or frame. Right-to-left paragraphs do the same from their own start edge (Windows Word 16.0.20625, table cells with Hebrew text in modes 15 and 14, start indent 30pt, hanging 20pt or none): the body follows the number directly for nothing and after one space for space, also where the number starts at the start indent, and a tab suffix advances past the number to the next stop.',
});

/** Lowest first-line body offset, from the start indent, that
 * WORD_NUMBERING_HANGING_REGION_SUFFIX_BODY admits: the paragraph frame edge. */
export function wordNumberingSuffixBodyFloorPt(leadingIndentPt: number): number {
  void WORD_NUMBERING_HANGING_REGION_SUFFIX_BODY;
  return -Math.max(0, leadingIndentPt);
}

export const WORD_NUMBERING_MARKER_PARAGRAPH_MARK_FALLBACK = defineCompatibilityRule({
  id: 'word-numbering-marker-paragraph-mark-fallback',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'numbering-marker-paragraph-mark-formatting',
    application: 'Microsoft Word',
    version: '16.111.1',
    platform: 'macOS 26.5.2',
  },
  description: 'When numbering-level rPr omits a marker formatting axis, Word takes that axis from the effective paragraph-mark rPr rather than a content run. A numbering-level concrete value or explicit auto remains authoritative, and body and text-box stories use the same cascade.',
});

/** Implemented by the parser (`resolve_numbering_marker`). */
export const WORD_NUMBERING_MARKER_BIDI_SIZE = defineCompatibilityRule({
  id: 'word-numbering-marker-bidi-size',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-045-rtl-document',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.2.39 gives szCs to complex-script content and does not say which size a list label has whose run properties state no direction. In a right-to-left paragraph (§17.3.1.6) Word on Windows and Mac gives it the complex-script size: in docx-045 C, with w:sz 9pt in the document defaults and no w:szCs (10pt), bullets and decimal labels of bidi paragraphs are 10pt. A label whose run properties state w:rtl keeps that direction. The font slots and the bold and italic axes of such a label were not measured and keep the ones of a left-to-right label.',
});

/** Implemented by the parser (`resolve_list_style_indents`). */
export const WORD_LIST_STYLE_INDENT_SCOPE = defineCompatibilityRule({
  id: 'word-list-style-indent-scope',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-178-list-style-indents',
    application: 'Microsoft Word',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §17.7.2 applies the paragraph style over the numbering and does not say what holds for the styles it is based on. In Word only the nearest style that states a w:numPr, and the styles based on it, beat the indents of the list level; an indent of an ancestor of that style does not, and a style that states a list or a level again starts anew. The same holds for w:numId 0, which switches the numbering off: the indents of the style with it and of those based on it stay, the inherited ones are dropped, also where no style has a list, and with w:numId 0 on the paragraph only its own indents stay. Evidence: Word for Windows PDFs of two documents. A heading style with a list on a parent with firstLine 36pt and a level of left 28.8pt, hanging 28.8pt has the number at the margin and the text 28.8pt further in (9 paragraphs). Right-to-left headings whose ancestors state left 0 or 27.35pt stand at the 21.6pt and 28.8pt of their levels, 13 of them under a parent that has a list and an indent of its own. The specimen docx-178 has one style per case: a style based on one with a list and an indent of its own keeps that indent, but not where it states only another level, and neither does a paragraph that states only a level. For w:numId 0 nine paragraphs, one property each: a style with it and left 80pt on a parent with a list and left 110pt, hanging 25pt stands at 80pt without a hanging indent, its child at 80pt or at its own 45pt; the same style without an indent, and every paragraph with w:numId 0 itself (style left 130pt, hanging 15pt without a list, its own or from a parent; a style with a list), stands at the margin.',
});

/** Compatibility projection governed by {@link WORD_NUMBERING_SUFFIX_COINCIDENT_LIST_TAB}. */
export function wordNumberingSuffixAcceptsCoincidentListTab(
  markerEndPt: number,
  stop: Readonly<{ pos: number; alignment: string }>,
): boolean {
  return stop.alignment === 'num' && Math.abs(stop.pos - markerEndPt) <= 1e-6;
}

export const WORD_TAB_STOP_PAGE_EDGE_CLAMP = defineCompatibilityRule({
  id: 'word-tab-stop-page-edge-clamp',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/rtl-tab-stops.test.ts#pins a page number to the left text margin when the stop is past it',
  },
  description: 'Clamp content assigned to a tab stop beyond the trailing text edge back onto that edge instead of placing ink outside the page content band. Evidence (observed Office behaviour): Word comparison of a corpus document (issues #820 and #830) in PR #835.',
});

export const WORD_DICTIONARY_SEA_ATOMIC_CHUNK = defineCompatibilityRule({
  id: 'word-dictionary-sea-atomic-chunk',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/sea-justified-fit.test.ts#Rule 2: a no-space chunk that fits a full line moves whole instead of splitting',
  },
  description: 'Move a glued dictionary Southeast-Asian chunk to a fresh line whole when it fits that full line, using dictionary breaks only when the chunk itself is overlong. Evidence (observed Office behaviour): Word PDF calibration fixture in issue #991 / PR #1003.',
});

export const WORD_NUMBERED_WINDOW_FRAME = defineCompatibilityRule({
  id: 'word-numbered-window-frame',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/layout/legacy-numbered-window-frame.test.ts#rebases automatic and authored stops without rebasing the implicit hanging stop',
  },
  description: 'Observed Office legacy false-flag frame: the original 40 numbered float-window rows and 48 controlled compatibility variants distinguish implicit hanging stops, custom stops, automatic grids, equality/pre-start exclusions, narrow heads and tight windows. The supported class is compatibility mode absent, 12 or 14; doNotSuppressIndentation, ww11IndentRules, doNotUseIndentAsNumberingTabStop and noTabHangInd must not be true. It is restricted to ordinary root-body horizontal LTR left/start paragraphs with self-owned initially unresolved floats, no external exclusions, no East Asian text or active line/character grid, a nonempty left text marker with TAB suffix, nonpositive first indent and supported left stops. For actual window origin g, left indent L and hanging H, marker origin is g+L-H; the implicit stop is max(L,g), custom stop c is g+c and the automatic grid is based at g. Actual marker advance q and the first atom are admitted in that same per-window frame through initial breaking, retry and retained placement; no font-derived offset or width correction is added. This is a bounded observation, not the true-flag rule of Part 4 sections 14.8.3.12, 14.8.3.16 or 14.8.3.31. Modern modes, RTL, external/mixed or pre-resolved exclusions, true flags and unsupported geometry retain the established path. Eight original below-float Y residuals remain; source partitions and horizontal improvement do not establish complete Word equivalence.',
});

/** Issue #2055 controls (blk-0898-floats-num-mode15, Windows Word 16.0.20527,
 * Courier New 12): a "1." marker with tab, space and nothing suffixes, left
 * 50 pt hanging 50 pt, square floats leaving the gaps [0,100], [150,250] and
 * [300,450] pt, 15-19 character head words, and a custom stop at 340 pt; a
 * tight triangle on the left whose edge moves the marker between line-grid
 * positions. */
export const WORD_NUMBERED_FIRST_LINE_GAP_FIT = defineCompatibilityRule({
  id: 'word-numbered-first-line-gap-fit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898-floats-num',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'A numbered first line beside floats takes the first window, in reading order and then down the page, that holds its first word after the marker body that window resolves (the body offset the indents give is no width floor for a window, before or after a rejection, so admission stays with break-time placement, hanging punctuation included; this follows from the per-window body: no control has that offset wider than a later window) (the WORD_NUMBERING_MARKER marker edge and suffix tab of issue #1883, per window): in mode 15 a 15 or 17 character word goes to the [300,450] gap with the marker at 300 and the body at the 324 pt default stop (the 340 pt custom stop for the custom row), although the first gap leaves 50 pt after its 50 pt body; an 18 or 19 character word that no gap holds goes below the floats (60 pt) with the body at 50 pt; beside the tight triangle the line steps to the grid line whose edge resolves a 144 pt body. Space and nothing suffixes follow the same order. Modes unset and 14 differ for a paragraph that anchors its own floats (the [300,450] body at the 336 pt stop, the 17 character and custom-stop rows below the floats, and the triangle rows at other positions), a separate pre-15 anchor-paragraph behaviour that is not reproduced. The suffix-space font discrepancy in these controls (marker-face 7.2 pt versus Word 3.34 pt) is handled separately by WORD_NUMBERING_SPACE_SUFFIX_ARIAL.',
});

/** Issue #2057 controls (blk-0898-floats-head-mode15, Windows Word 16.0.20527,
 * Courier New 12; both, left, distribute and the three kashida types). */
export const WORD_OVERLONG_HEAD_AFTER_ANCHOR = defineCompatibilityRule({
  id: 'word-overlong-head-after-anchor',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'blk-0898-floats-head',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'A first word wider than the whole line that follows the anchor of a floating object starts on the first line that admits it: in mode 15 an 80 character word (576 pt) beside a 100 pt window, under a 10 or 40 pt square float, is broken from the float bottom (66 + 14 characters at 10 and 40 pt), as a word that fits the band moves whole to the float bottom. The anchor character has no advance, so the line holding only it is the word\'s empty line; ending that line first would set the word one line lower. The same holds in every mode for a float that does not narrow the line (blk-0898-floats-negind, a 720 pt word after the anchor of a float 1 pt past the band edge: its first piece starts the paragraph in modes unset, 11, 12, 14 and 15). Before mode 15 (modes unset and 14) Word breaks a narrowed anchor paragraph\'s first word inside the window (40 pt: 5 characters, 100 pt: 13, fewer under medium and high kashida) on every line beside the float when the paragraph is the first on its page, and otherwise sets it below (these paragraphs have w:keepLines; word-square-wrap-gap (4)). The controls hold Latin words only (one run; a word joined across differently formatted runs takes the same line); a Thai, Lao or Khmer dictionary word wider than the line after an anchor (alone or joined with other runs into one unit) is not measured and keeps the previous behaviour (the anchor-only line is ended before the word), pending Word measurements.',
});

export const WORD_OVERLONG_TOKEN_EMERGENCY_BREAK = defineCompatibilityRule({
  id: 'word-overlong-token-emergency-break',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'overlong-unit-width-sweep',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Text between two break opportunities that is wider than its line starts a line of its own and is cut at the last character that fits, whatever character then leads the next line, so that no text leaves the content band. Evidence: Windows Word 16.0.20625 PDF exports of self-authored controls (Calibri 11pt, en-US, compatibility mode 15) that sweep the text width in 1pt steps: word|—”, word—|”, word-|”, word—|, then, aaaa—|)bbbb, aaaa—)|bbbb, aaaa|—)bb|bb, “aaaa|”—|bbbb, “bbbb|” and (bbbb|), each at the widths that hold the first piece and not one more character; in fixed cells of 50pt mmmm”)n|nnn and mmmmm|—”. Library policy, unmeasured: a cut falls between grapheme clusters, at a formatting seam as anywhere else; words of other scripts than Latin are cut the same way (those of WORD_KOREAN_WORD_BREAKS are measured); and a mark that ends CJK text (also after other such marks) follows WORD_KINSOKU_TABLES instead.',
});

/** Korean text breaks between words: LayoutTextSeg.wholeWord. */
export const WORD_WRAP_OFF_CHARACTER_BREAKS = defineCompatibilityRule({
  id: 'word-wrap-off-character-breaks',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-179-table-line-and-box-rules',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.45: with w:wordWrap off a line breaks between characters. [MS-OI29500] §2.1.67 limits that to Korean text, yet Windows Word breaks Latin words, digit strings and URLs at any character in English and in Japanese text, in the body and in a table cell, left-aligned and justified, in modes 14 and 15; a line may begin with a hyphen. Marks that may not begin or end a line keep to it (§17.3.1.16). With the attribute omitted or on, words stay whole. Not measured, and left whole: right-to-left text and Thai, Lao and Khmer.',
});

export const WORD_KOREAN_WORD_BREAKS = defineCompatibilityRule({
  id: 'word-korean-word-breaks',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'korean-words-sweep',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.45 (wordWrap) breaks text of languages with spaces at words and, when off, at characters; [MS-OI29500] §2.1.67 limits Word to Korean text without saying what that is. In a run whose East Asian language (w:lang@w:eastAsia, its own or inherited) is Korean, a line ends only at a space, U+3000 included, and after a dash of WORD_DASH_LINE_BREAKS: Hangul, Han, kana, jamo, digits, Latin letters, symbols and full-width marks between two spaces are one word, across formatting seams and also without any Hangul (한글漢字, 2025년3월에, 「한국」를, 漢字漢字). In a run of another language, or of none, only Hangul holds together, as Latin letters do, while Han, kana and full-width marks keep their breaks and kinsoku. The language of the document defaults decides nothing by itself. A word wider than its line starts a line of its own and is cut at the last character that fits, whatever leads the next line (WORD_OVERLONG_TOKEN_EMERGENCY_BREAK): closing marks begin lines there and opening marks end them. The word moves whole in justified and distributed lines too, and it is the least width of an AutoFit cell, the automatic gaps between its Hangul and its letters or digits included. With w:wordWrap off a line ends between any two characters under the table of WORD_KINSOKU_TABLES, and a word widens no cell. Evidence: Windows Word 16.0.20625 PDF exports of 18 self-authored controls (Batang and Times New Roman 12pt; docDefaults eastAsia ko-KR, ja-JP, zh-CN and none, also with runs of the other language; compatibility mode 15, and 14 with and without compressPunctuation; left-aligned and justified; w:kinsoku off; words, marks, digits, Latin letters, jamo, kana, Han and dashes over sweeps of the text width; bold and language seams; 100 marks at both line ends with w:wordWrap off) and of 3 with AutoFit tables of narrow cells, w:wordWrap on and off. Not covered: such a word that does not fit behind a tab. Word takes the tab down with it as with a Latin word (3 more controls, modes 14 and 15), here the line ends after the tab, because WORD_TAB_GLUED_TO_FOLLOWING_TEXT is limited to words of one segment. Unmeasured: earlier modes and distributed lines, which follow the same rule, and, left as before, Thai, Lao and Khmer text beside such a word and text of the OpenDocument reader.',
});

/** Applied by the parser (xml_util.rs `signed_twips_measure`). */
export const WORD_DECIMAL_LINE_SPACING = defineCompatibilityRule({
  id: 'word-decimal-line-spacing',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'decimal-line-spacing',
    application: 'Microsoft Word',
    version: '16.0',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.18.81 makes the bare form of w:spacing@w:line an integer. A producer of converted PDF pages writes it with decimals (w:line="254.44364547729492" w:lineRule="auto"), and Word reads the number: the Word for Windows PDF of such a document has 9 pages against 8 at single spacing, and all its 294 lines stand within 0.12pt of the layout that keeps the fraction, which cut off would add up to about 1pt on a page.',
});

/** Applied by the parser (parser/paragraph_content.rs `parse_para_content`). */
export const WORD_LINE_BREAK_OUTSIDE_RUN = defineCompatibilityRule({
  id: 'word-line-break-outside-run',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'line-break-outside-run',
    application: 'Microsoft Word',
    version: '16.0',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.3.1 places w:br in a run; the schema does not allow it directly in w:p. Producers that build documents from HTML write it there, between the runs, without a type. Word breaks the line at it: the Word for Windows PDFs of 11 such documents (all mode 12) start a new line after it. An explicit type of textWrapping, the default of §17.3.3.1, is read the same (by the specification, not observed); page and column breaks, and other content, outside a run were not found and stay unread.',
});

export const WORD_DASH_LINE_BREAKS = defineCompatibilityRule({
  id: 'word-dash-line-breaks',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'dash-line-break-sweep',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'UAX #14 classes U+002D as HY (LB21 no break before it, LB25 none before a digit), U+2013 as BA and U+2014 as B2 (LB17 none between two, LB31 a break before one). Word instead decides per document. In compatibility mode 15 with any characterSpacingControl, and in earlier modes with it absent or doNotCompress, it breaks after each of the three wherever it stands, directly after CJK text too, and never before one, except after another dash: a run of them breaks between any two. In modes below 15 with compressPunctuation or compressPunctuationAndJapaneseKana U+002D and U+2014 give no break inside a word, Latin words included: the word moves whole and is cut at the last character that fits when it is wider than the line. U+2013 still breaks there in mode 14, not in mode 12. Evidence for the first case: Windows Word 16.0.20625 PDF exports of self-authored controls (Calibri 11pt, en-US, 200pt text width, the token moved across the line end by 0 to 24 lead letters i in steps of two after five lead words): aaaa--|bbbb, aaaa---|bbbb, aaaa--|-bbbb, aaaa--|--bbbb and a-----|-------b break at whichever dash fills the line; 1--|2, 10--|20, 5--|abc, abc--|5; word-initial --|option, -|12345678 and -|abcdefgh after a space; aaaa-|>bbbb, aaaa<--|bbbb, xn--|abcdefgh; standalone runs of 3, 6, 20 and 40 hyphen-minuses, en dashes and em dashes (also after Name:) fill the line inside the run; aaaa––|bbbb, aaaa–|–bbbb and aaaa—|bbbb; the same breaks inside an internal hyperlink. Controls that sweep the text width in 1pt steps (Calibri 11pt with MS Mincho, docDefaults eastAsia ja-JP and en-US) add: between kana one or two U+002D, U+2013 or U+2014 and four U+2014 split between any two dashes, before the first and after the last, with and without w:hint eastAsia; ——」 splits between the dashes and —」 stays together, 「—|— leaves no 「 at a line end; after kana 10–|20 and ab—|cd break on the line the word starts on, and the word moves whole only when not even the piece up to its dash fits; aaaa—|“bbbb”, aaaa-|“bbbb” and aaaa—|(bbbb) break before the opening mark, while word—”, word-”, word—, and aaaa—) stay together on a line that holds them; etc.—|aaaa, p.–|q., [10]-|[12], (-|123) and “aaaa”—|bbbb; the first column of an AutoFit table narrows to mmmm--, mmmm–, mmmm— or mmmm- of mmmm--nnnn and the like. Runs of _, =, * and ~, label_____, a spaced en dash and aaaa-1 keep their existing breaks. Evidence for the split by document: the same 1pt sweeps with E-|mail, ab-|cd, 10-|20, 2026-|12-|22, 10–|20, ab—|cd, ab-|-|cd and https://ab.cd/ef-|gh after な and after 、 (Calibri and MS Mincho in the Latin slots), in mode 15 with characterSpacingControl absent and each of its three values, in modes 14 and 12 with it absent, and in mode 14 with doNotCompress, all with the breaks shown; in mode 14 with both compressing values and in mode 12 with compressPunctuation each word stays whole, except 10–|20 in mode 14. Mode 14 with compressPunctuation also gives nnnn|word—”, nnnn|aaaa—(bbbb), nnnn|etc.—aaaa and nnnn|[10]-[12] at widths that hold the piece up to the dash, the overwide aaaa—(b|bbb), etc.—a|aaa and [10]-[1|2], and p.–|q.; between kana -- and —— stay together there and break before か, while —|— with w:hint eastAsia, set in the East Asian font, splits as full-width text does. Tokens of 45 to 80 characters (URLs and a chain of hyphenated words) after Japanese and Latin text, left-aligned and justified, follow the same split in modes 14 and 15. The Latin font, w:hint, the character before the word, a line grid, useFELayout and the East Asian language of docDefaults change nothing. Inferred, not measured: a mode below 14 other than 12 and an absent compatibilityMode follow mode 12, and table cells of the second case follow its paragraphs. Library policy, unmeasured: the opportunities are decided on the complete displayed text, whatever its font and formatting seams, and every layout reads them. A seam before a dash is no opportunity, except after a space, another dash or CJK text, whose boundaries the kinsoku tables decide. It joins the dash for ordinary breaks only: a unit wider than its line is cut there as between any two of its characters, an opening mark before the dash moving down with it and a closing mark that ends CJK text, dashes between them included, taking the dash down. UAX #14 keeps the classes it forbids a break before (closing punctuation, infix and symbol separators, exclamation, quotation marks except the opening U+201C and, unmeasured with it, U+2018, inseparables, nonstarters, glue, word joiner, and break-after characters other than the three dashes) together with the dash before them, as does LB21a after a Hebrew letter and U+002D (a second dash included), an authored no-break range and a joiner after the dash. The kinsoku rules of the pass veto an opportunity that would begin a line with a character they keep from a line start or end one with a dash they keep from a line end, except that a U+002D between two letters or digits always breaks. The displayed text of an external hyperlink follows the same rule: of the 86 line ends inside such a URL in the Word for Windows PDFs of a survey of about 1,100 public and private documents (all mode 15 without punctuation compression), 63 stand after a hyphen-minus, 3 of them in the host name, none after /, ? or &, and the other 23, among letters, digits and one _, are cuts of a URL wider than its line. Such a URL starts on the next line, and not after a / that fits beside the text before it, in the 4 places of these PDFs where a / of its path fits there and its first hyphen, if it has one, does not; one of them has formatting seams inside the URL. Other dash characters (U+2010, U+2012, U+2015, U+2212) keep their existing breaks. A dash that gives no break in the second case still leaves the boundary before CJK text to the kinsoku tables.',
});

/** {@link WORD_DASH_LINE_BREAKS}: the three dashes it governs. */
export function isWordLineBreakDash(codePoint: number): boolean {
  return codePoint === 0x2d || codePoint === 0x2013 || codePoint === 0x2014;
}

/** {@link WORD_DASH_LINE_BREAKS}: whether the document breaks words after
 * `dash`. */
export function wordDashBreaksWords(dash: number, breaks: DashLineBreaks): boolean {
  return breaks === 'all' || breaks === 'uax14' || breaks === 'en-dash' && dash === 0x2013;
}

/** {@link WORD_DASH_LINE_BREAKS}: whether a line may break after the dash
 * `dash`, the base of whose preceding cluster is `before`, ahead of `after`,
 * the start of a word of {@link WORD_KOREAN_WORD_BREAKS} where `wholeWord`.
 * The kinsoku rules are the caller's; CJK text after a dash is left to them. */
export function wordDashBreaksBefore(
  before: number | undefined, dash: number, after: number, breaks: DashLineBreaks, wholeWord?: true,
): boolean {
  const cjkAfter = !wholeWord && isCjkBreakChar(after) && !/\s/u.test(String.fromCodePoint(after));
  if (!wordDashBreaksWords(dash, breaks)) return cjkAfter;
  const afterClass = lineBreakClass(after);
  // LB21a (Unicode 17): HL (HY | HH) × [^HL], a following dash included.
  if (dash === 0x2d && before !== undefined && lineBreakClass(before) === 'HL') return afterClass === 'HL';
  return breaks !== 'uax14' && isWordLineBreakDash(after) || !DASH_FOLLOWER_NO_BREAK_CLASSES.has(afterClass)
    || after === 0x201c || after === 0x2018 || cjkAfter;
}

/** UAX #14 classes no break may precede after HY or BA: LB7 to LB13, LB19
 * (the opening quotation marks excepted), LB21 and LB22. A combining mark or
 * joiner never follows a cluster end. */
const DASH_FOLLOWER_NO_BREAK_CLASSES: ReadonlySet<string> = new Set([
  'BK', 'CR', 'LF', 'NL', 'SP', 'ZW', 'CM', 'ZWJ', 'WJ', 'GL',
  'CL', 'CP', 'EX', 'IS', 'SY', 'QU', 'BA', 'HY', 'HH', 'NS', 'IN',
]);

/** {@link WORD_DASH_LINE_BREAKS}: whether a seam between `before`, the base
 * of a cluster, and a dash is no break opportunity. */
export function wordDashJoinsAfter(before: number): boolean {
  return !isWordLineBreakDash(before) && !isCjkBreakChar(before)
    && !['SP', 'ZW', 'ID'].includes(lineBreakClass(before));
}

export const WORD_RUN_VERTICAL_ALIGN_BASELINE_SHIFT = defineCompatibilityRule({
  id: 'word-run-vertical-align-baseline-shift',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/run-char-metrics-render.test.ts#w:vertAlign raises superscript, lowers subscript, and leaves ordinary baselines unchanged',
  },
  description: 'Retain the established run-level baseline displacement for vertically aligned text: superscript rises by 0.35 of its authored font size and subscript falls by 0.15, while the separately authored w:position remains additive. Library policy, no Office measurement: super/subscript shift of 0.35/0.15 em with the 0.65 size (PR #8); ECMA-376 §17.3.2.42 gives no amount, and the font rule (OS/2 ySuperscriptYOffset / ySubscriptYOffset) is not in the reference metrics table.',
});

/** ECMA-376 §17.3.2.42 draws superscript and subscript in a smaller size and
 * does not say which size counts for the line (§17.3.1.33). */
export const WORD_SUPERSCRIPT_LINE_BOX = defineCompatibilityRule({
  id: 'word-superscript-line-box',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'superscript-line-box',
    application: 'Microsoft Word',
    version: '16.0',
    platform: 'Windows',
  },
  description: 'Superscript and subscript count in the line with the box of the run\'s own size, where the run would stand without w:vertAlign. Windows Word controls, 10pt Arial, mode 15, off the grid and on an 18pt lines grid: one 16pt superscript or subscript letter makes a line as high as a 16pt letter on the baseline does (17.2 and 12.7pt from the lines before and after, 29.3 and 24.7pt on the grid), a 10pt one adds nothing, and paragraphs that hold only a 16pt superscript letter take 18.4pt each, as with a 16pt letter. An empty paragraph whose mark is superscript is as high as with a plain mark, and a superscript or subscript mark raised by 6pt as high as a plain mark raised by 6pt (11pt Arial, modes 14 and 15, off the grid and on an 18pt lines grid). Library scope: vertical sections follow the same rule and were not measured. LibreOffice line boxes keep the reduced size.',
});

export const WORD_POSITIONED_RUN_LINE_BOX = defineCompatibilityRule({
  id: 'word-positioned-run-line-box',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'positioned-run-line-box',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.2.24 raises or lowers a run by w:position and §17.3.1.33 sizes the line; neither says how the two meet. Word moves the whole box of the run and makes the line from the largest ascent and descent of the moved boxes above and below the baseline, which cannot go below zero. Text that is raised as a whole line therefore stands as if it were not raised, and the line grows below it by max(0, raise - descent); a line lowered as a whole stays as it is. What the positions add to the box the same runs make unmoved is not multiplied by an automatic multiple. An at-least height is compared with the sum and stands above it, a lines grid counts its cells from the sum and centres it. An exact line does not grow, so its text moves by the whole position. A tab\'s leader stands at the position of the tab, but the tab adds nothing to the line of its text (WORD_TAB_BESIDE_TEXT_LINE_HEIGHT). A run with ruby moves with its guide and counts in the line as if it were not moved, so a raised guide can reach into the line above. Windows Word controls, modes 14 and 15 with equal results, positions 0, 1.5, 3, 6, 12 and -6pt, automatic 1, 1.15 and 2, at least 10 and 30pt, exactly 20pt, three lines per case, off the grid and on an 18pt lines grid: 10 and 16pt Arial, 72 cases per document; Segoe UI Symbol before Arial, Arial before Times New Roman, 10 before 16pt, text before superscript, and an unmoved 10pt run before a moved one of 10 or 16pt, 216 cases per document. 10pt Arial lines take 11.5, 12.4, 15.4 and 21.4pt for a raise of 1.5, 3, 6 and 12pt and 17.1pt at 1.15 with 6pt; beside unmoved text a raise of 3pt takes 14.5pt, and 16.3 and 26pt at 1.15 and 2. 44 cases per mode of tab leaders and ruby, positions -6 to 12pt of the text, the tab and the ruby run, together and apart. Word for Mac 16.112.4 gave the same heights under automatic multiples for Arial, Calibri and Times New Roman of 8, 10 and 16pt. Library scope: horizontal lines; vertical sections have their own rule (word-vertical-line-centred-box).',
});

export const WORD_TAB_LEADER_GRID = defineCompatibilityRule({
  id: 'word-tab-leader-grid',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-046-lists-contents-dropcap',
    application: 'Microsoft Word',
    version: '16',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.37 and §17.18.72 fill the room of a tab with its leader character and do not say where the characters stand. Word counts them from the left edge of the page: each stands at a whole number of its own advances, from the first that is not before the tab to the last that ends within it, so the leaders of lines of one size stand below each other. All eight contents lines of docx-046 and docx-184 show it in the PDFs of Word for Windows (advance 2.40pt) and Word for Mac (2.41pt), each within 0.05 of an advance, where the left margin is no whole number of advances. The Word PDFs of about 75 other documents agree, with more than 700 hyphen, underscore and middle dot leaders, and with leaders in table cells, which count from the page edge too and not from their cell; in a turned cell (§17.4.72) they count from the edge of the cell, along its turned lines. Right-to-left paragraphs keep the characters centred in the tab. Not measured: a tab of less than two advances, which has no character where the grid leaves no whole one in it, text boxes in cells, which count from the page edge like other text, turned text boxes, which count from their own origin like turned cells, and vertical sections, which count from the edge where the lines of the page begin; a heavy leader is drawn with underscores and follows them.',
});

/** {@link WORD_TAB_LEADER_GRID} in a paragraph of this direction. */
export function wordTabLeaderStandsOnGrid(baseRtl: boolean | undefined): boolean {
  void WORD_TAB_LEADER_GRID;
  return baseRtl !== true;
}

/** ECMA-376 §17.3.2.10 sets a run with w:vert across the vertical line; how
 * much of the line it takes is not stated. */
export const WORD_TATE_CHU_YOKO_LINE_CELL = defineCompatibilityRule({
  id: 'word-tate-chu-yoko-line-cell',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-029-vertical-text-box',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.2.10 writes a w:eastAsianLayout w:vert run horizontally inside the vertical line and lets w:vertCompress fit it to the line, but does not say how far the run advances the line. Word sets the run as a small horizontal line across the column: along the column it takes the horizontal single line of its face (for a Far East face with the 1.3 factor), its baseline stands where that line has it, and no automatic East Asian space (§17.3.1.2, §17.3.1.3) is added beside it. Evidence, Windows PDFs of the public specimens, the same within 0.1pt in the PDFs of Word for Mac: docx-029 (an eaVert text box, 12pt Noto Sans JP, w:vertCompress) puts the character after each of "10" and "12" 22.56 and 22.59pt after the end of the one before, against a single line of 22.59pt (1.448 x 1.3 em), with the digits at their full height; docx-007 (a tbRl section, 9pt Noto Sans) 12.24 and 12.27pt against 12.26pt (1.362 em). The baselines stand 16.56pt and 9.60pt into those cells, where the lines have them at 16.52 and 9.62pt. Both runs are narrower than their line; how w:vertCompress narrows a run wider than it, as four digits are, was not measured, and such a run is drawn at its own width. Vertical table cells were not measured either and do not take this cell. A run of full-width digits is set like the East Asian text around it and keeps a cell of one em, as do faces without a known design box.',
});

/** ECMA-376 §17.9.24 gives a numbering marker the run properties of its level;
 * how its w:position (§17.3.2.24) meets the line of the text is not stated. */
export const WORD_NUMBERING_MARKER_POSITION = defineCompatibilityRule({
  id: 'word-numbering-marker-position',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'numbering-marker-position',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'A numbering marker takes the w:position of its level\'s run properties, else that of the paragraph mark, and stands that far above or below the baseline of the first line, whatever the position of the text. A raised marker counts in the first line with the ascent of its moved box; its descent never counts. An empty paragraph follows the same rule with the box of its mark. Windows Word controls, modes 14 and 15 with equal results, 86 cases each: 10pt Arial numbers and Symbol bullets, positions -6, 0, 3, 6 and 12pt on the text and the mark together, on the text alone, on the mark alone and on the level (-6, 0, 3 and 6pt under marks of -6, 0 and 6pt), empty and with text, suffix tab, space and nothing, markers of 8 and 16pt, automatic 1, 1.15 and 2, at least 30pt and exactly 20pt. Library scope: horizontal lines; a picture bullet takes the position too, which was not measured, and a marker on an active lines grid keeps its cells.',
});

/** ECMA-376 §17.3.2.24 moves text with w:position and does not say whether
 * the property of a paragraph mark, which draws nothing, counts. */
export const WORD_MARK_POSITION_LINE_HEIGHT = defineCompatibilityRule({
  id: 'word-mark-position-line-height',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'mark-position-line-height',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The mark\'s own w:position moves the box of the line that the mark alone makes, the line of an empty paragraph or the last line of a paragraph that holds only tabs or anchors (WORD_TAB_ONLY_LINE_MARK_HEIGHT, WORD_ANCHOR_LINE_HEIGHT). A raise adds what the descent of the face does not hold, so the line is the single line plus max(0, raise - descent), and that sum stands wherever the single line does: an automatic multiple multiplies it, an at-least height is compared with it, a lines grid counts its cells from it, and a page has to hold it. A lowered mark changes nothing, and neither does any position under exact spacing. This is not the line of raised text, whose multiple leaves the addition out (word-positioned-run-line-box). The position of an anchor\'s run never counts. Windows Word controls, modes 14 and 15 with equal results, 216 cases each off the grid and on an 18pt lines grid, three equal paragraphs per case: empty, text and tab-only paragraphs of 10 and 16pt Arial, positions 0, 1.5, 3, 6, 12 and -6pt, automatic 1, 1.15 and 2, at least 10 and 30pt, exactly 20pt. A 10pt empty paragraph (11.5pt, descent 2.1pt) takes 11.5, 12.4, 15.4 and 21.4pt for 1.5, 3, 6 and 12pt, 14.3 and 24.7pt at 1.15 and 2 with 3pt, and on the grid two cells with 12pt. 45 page-end cases per mode, 11pt with 0, 3 and 6pt: the paragraph moves on when its whole line does not fit. Anchor-only paragraphs, modes 11, 12, 14 and 15, in the body and in a cell: 16.3pt for a mark raised by 6pt against 12.7pt, whatever the position of the anchor\'s run. Library scope: horizontal lines with Word line boxes; a vertical section and LibreOffice line boxes were not measured and keep their line, and a lowering larger than the ascent was not measured.',
});

/** Compatibility projection governed by
 * {@link WORD_RUN_VERTICAL_ALIGN_BASELINE_SHIFT}. */
export function wordRunVerticalAlignRaisePt(
  verticalAlign: string | null | undefined,
  authoredFontSizePt: number,
): number {
  if (verticalAlign === 'super') return authoredFontSizePt * 0.35;
  if (verticalAlign === 'sub') return -authoredFontSizePt * 0.15;
  return 0;
}

export const WORD_FAR_EAST_SINGLE_LINE_FACTOR = OFFICE_FAR_EAST_SINGLE_LINE_FACTOR;

export const WORD_INLINE_PICTURE_AUTO_LEADING = defineCompatibilityRule({
  id: 'word-inline-picture-auto-leading',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'inline-picture-auto-leading-height-matrix',
    application: 'Microsoft Word',
    version: '16.113.2',
    platform: 'macOS 27.0',
  },
  description: 'For an inline picture or drawing shape (wp:inline WPS or in-flow VML text box) with automatic spacing at or above one line, add the authored leading of the selected text/paragraph-mark face to the natural drawing/text baseline union, rather than multiplying the drawing height. Image-only, text-only and alternating 28.35pt-picture controls at line=240/259 and exact=259 distinguish the two advances; earlier Word controls covered picture heights 5–255pt at auto multiples 1, 1.079 and 1.15. Windows Word 16.0.20527 issue #2063 PDF controls (72 inline cases across no-styles/docDefaults documents, compatibility mode omitted/15) also establish box-only single spacing equal to box height and mixed-text box bottoms on the baseline. At 1.5 spacing a 40pt box with a 10pt Times New Roman mark adds about 5.74pt, not 20pt. Additional Windows mode-15 controls with Times New Roman, Arial and Yu Mincho distinguish document defaults, resolved Normal/default styles, an applied paragraph style, direct drawing-run font/size and direct paragraph-mark formatting: automatic leading follows the effective outer drawing run, with paragraph style below direct run rPr; a direct paragraph mark does not select it. Literal pictures and WPS shapes agree. Grid-snapped allocation remains independent. When an authored face is unavailable, the selected fallback supplies its own metrics; direct paragraph-mark size must not compensate for that resource difference. ECMA-376 §17.7.5.1 leaves omitted document defaults application-defined. Without document/style font declarations, preserve unspecified font slots and selected generic metrics rather than guessing an Office host default or borrowing the direct paragraph mark. In controlled inline-object clones, explicit Times New Roman 10pt default-font declarations make the renderer’s source-case page boundaries agree with Word; their fontless originals can differ. Fully authored Windows mode-15 auto-single controls use outer run8/20pt, object8/40pt and mark8pt: 16 WPS cases cover Times New Roman/Arial, four literal-picture cases cover Times New Roman, and four static VML textbox cases cover Times New Roman. DrawingML WPS and literal pictures reserve their outer-run natural minimum as extra ascent while preserving actual suffix descent; large objects retain their actual geometry. The static in-flow VML textbox controls have the same minimum advance but keep their object top, reserving extra below the visible box. The minimum is limited to horizontal off-grid main-body flow, with mixed ordinary text admitted only for DrawingML; mixed VML, relative VML, active WordArt including retained textbox content, unknown/public origins, ruby, numbering, frames and other stories remain outside this measured class. The parser retains actual source provenance; this minimum is not an invisible glyph or additional descent. The earlier box-height-only observation applies when the resolved outer-run minimum does not exceed the actual union. The minimum is that of the Latin face of the run, also in a document with East Asian text: Windows PDF controls in mode 15 (picture-line, pictures of 5 to 40pt, alone, with spaces, letters and kana) give 24.2 and 35.1pt at Times New Roman 10.5 and 20pt with MS Mincho as the East Asian face, whose own lines are 25.7 and 38.1pt. Before mode 15 the paragraph mark gives this least line instead of the runs of the drawings, again with its Latin face and whatever its w:hint: Windows PDF controls (picture-min, modes 14 and 15; pictures of 5 and 16pt, runs and marks of 8 and 20pt in Times New Roman and MS Mincho, letters, no-break spaces and two pictures on the line) give 21.3, 35.1 and 38.1pt by the mark in mode 14 and by the run in mode 15. The leading of 0.8 and 1.5 lines comes on top in the same way, from the Latin face too where the line holds drawings only, on horizontal pages. Not reproduced: in mode 14 a space or a tab before the picture gives the line its own size (WORD_SPACE_LINE_HEIGHT, WORD_TAB_BESIDE_TEXT_LINE_HEIGHT). Modes 11 and 12 and an omitted mode are taken like 14 without a control. A LibreOffice line of pictures has their height alone. Minimum-height (atLeast) spacing remains outside this outer-run minimum rule. Controlled cases retain a preexisting object-top mismatch with Word even when line advance agrees; synthetic host metrics must not compensate for that separate limitation. Exact spacing and lines without inline pictures/shapes retain their own allocation. The minimum holds at automatic multiples above one too, and for a drawing group (wp:inline WPG): the Word for Windows PDF of a mode-15 document with ruled lines drawn as groups of 0.48pt in runs of Calibri 11pt has them on lines of 14.5pt at line=259, the single line of the run times 1.079 (text baselines within 0.3pt on all 16 pages). A chart takes the leading like a picture: the Word for Windows PDF of a document without compatibilityMode has a chart of 236pt in a paragraph at double spacing and 4 pages, 5 if the chart is doubled too (one document; other multiples and modes are inferred).',
});

export const WORD_INLINE_PICTURE_LINE_FIT = defineCompatibilityRule({
  id: 'word-inline-picture-line-fit',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'picture-width',
    application: 'Microsoft Word',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows (ExportAsFixedFormat)',
  },
  description: 'ECMA-376 §20.4.2.7 gives an inline drawing its extent in EMU and does not say when a line holds it. Word counts whole twips (635 EMU): a picture less than one twip wider than the rest of the line stays on it. Producers write such pictures, a column width in millimetres or pixels turned into EMU. Windows Word PDFs, modes 14 and 15 with equal results: a picture after four ideographic spaces in an indented line, 100, 300, 500 and 600 EMU wider than the room stays, 700 to 25400 EMU wider goes to the next line; the same with 40005 EMU (63 twips) of wp:effectExtent, which counts. The advance and the painted size keep the authored width. Not measured: several pictures on one line, whose earlier ones count in full, and charts and shapes, which must fit as authored. LibreOffice has no such room (headless PDF export: two frames as wide as the line do not fit it, 0.1pt less does), and a source laid out like it has none either.',
});

/** The width of an inline picture that has to fit its line, in whole twips. */
export function wordInlinePictureLineFitWidthPt(widthPt: number): number {
  void WORD_INLINE_PICTURE_LINE_FIT;
  return Math.floor(widthPt * 20 + 1e-6) / 20;
}

export const WORD_INLINE_OBJECT_POSITION = defineCompatibilityRule({
  id: 'word-inline-object-position',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'inline-object-position-matrix',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.2.24 raises or lowers the content of a run by w:position relative to the baseline but does not say how a positioned inline object takes part in its line. Windows Word 16.0.20527 controls (compatibility mode 15, Times New Roman 10pt; DrawingML wp:inline pictures and VML w:pict pictures; 16pt and 30pt objects; position -15, -5, 0 and +5pt; box-only lines and lines with text on both sides; automatic single and 1.5 spacing) move the object with its run: its box ends position above the baseline instead of on it, and the line takes the union of that shifted box with the text, exactly as a positioned glyph box. A raised object adds its raise above the baseline; a lowered one moves its descent below the baseline and the text rises toward the line top (a 16pt object lowered 15pt in a text line: 24.4pt line, text 6.6pt higher than unpositioned). DrawingML and VML pictures agree to 0.1pt, and the automatic multiple adds the same leading as without a position. Exact line spacing is a separate rule (WORD_INLINE_OBJECT_EXACT_LINE).',
});

/** WORD_INLINE_OBJECT_POSITION: an inline object's extent around the
 * baseline after its run's §17.3.2.24 raise (+) / lower (-). */
export function wordInlineObjectPositionedExtentPx(
  heightPx: number,
  positionPx: number,
): Readonly<{ ascentPx: number; descentPx: number }> {
  void WORD_INLINE_OBJECT_POSITION;
  return {
    ascentPx: Math.max(0, heightPx + positionPx),
    descentPx: Math.max(0, -positionPx),
  };
}

export const WORD_VERTICAL_INLINE_OBJECT_AXIS = defineCompatibilityRule({
  id: 'word-vertical-inline-object-axis',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'inline-picture-vertical-axis',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §20.4.2.8 places an inline object like a glyph and says nothing of vertical text. In a tbRl section Word centres the object, which stands upright, on the axis of the line, as it does the text (WORD_VERTICAL_LINE_CENTRED_BOX), instead of standing it on a baseline; w:position moves it across the line from there, and the line holds the union of the moved object and the centred text. So a picture alone stands in the middle of its line whatever its raise, and a 20pt picture raised by 6pt beside 10.5pt text lies 1.6pt off the middle, the text 4.4pt on the other side. Evidence: 170 cases per mode (14 and 15 alike) of pictures 12 to 50pt across the line, raised and lowered by 0, 3 and 6pt, alone and beside MS Mincho text, on an 18pt line grid with single spacing and atLeast 10, 30 and 45pt, and off the grid at single spacing; tbRlV places a plain picture beside text in the same way. The same holds in eaVert and mongolianVert text boxes and in tbRlV cells, on and off the grid; in a tbRl cell, whose text is turned whole, the object stands on the baseline as in horizontal text (240 cases per mode in these four containers, 12 to 30pt pictures, raise up to 12pt). Not followed: Word paints a raised picture whose raise is more than half its height that much nearer to the axis than the room it takes, in tbRl cells any raised picture on the baseline, and in a mongolianVert box a raised picture as if it were lowered; the lines are as high and the text stands as stated here. Library scope: every upright vertical line of a Word producer without exact spacing, which follows WORD_INLINE_OBJECT_EXACT_LINE.',
});

/** WORD_VERTICAL_INLINE_OBJECT_AXIS: the raise over the axis of an object that
 * the line model stands on its baseline. */
export function wordVerticalInlineObjectPositionPt(heightPt: number, positionPt: number | undefined): number {
  void WORD_VERTICAL_INLINE_OBJECT_AXIS;
  return (positionPt ?? 0) - heightPt / 2;
}

export const WORD_INLINE_OBJECT_EXACT_LINE = defineCompatibilityRule({
  id: 'word-inline-object-exact-line',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'inline-object-position-matrix',
    application: 'Microsoft Word',
    version: '16.0.20527 and 16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.33 fixes an exact line at its authored height but does not place inline objects in it. Windows Word 16.0.20527 controls (Times New Roman 10pt; DrawingML wp:inline pictures and VML w:pict pictures of 16pt and 30pt; run position -15, -5, 0 and +5pt; box-only lines and lines with text on both sides) keep the baseline four fifths down the line whatever the objects, as for text: the text of a line with a 30pt picture stays where it is beside a 16pt one, and each object stands on that baseline moved by its run position (WORD_INLINE_OBJECT_POSITION). This holds for exact 8, 10, 24, 36 and 48pt lines, in compatibility modes omitted, 12, 14 and 15, on a 20pt lines grid (the exact line itself does not snap), and in body paragraphs, headers, footers, footnotes, table cells and text boxes. A DrawingML picture is clipped to the line box (a 30pt picture in a 24pt line shows only the 19.2pt above the baseline) in body paragraphs, headers, footers and footnotes. Table cells and text boxes apply their own content clips (word-cell-content-clip and word-text-box-content-clip); a VML picture is never clipped and overlaps the neighbouring lines. Vertical sections (tbRl and tbLrV, exact 24pt, compatibility mode 15; the same DrawingML and VML pictures with position -5, 0 and +5pt) keep the exact line too: the line pitch and the text do not move, but the upright object hangs from the line top moved by its run position instead of standing on the baseline (a 40pt-wide picture lowered 5pt shows the 19pt between its top and the far line edge; DrawingML clipped to the line, VML overlapping the next line). In tbLrV the VML picture does the same, but the clipped DrawingML picture hangs from the mirrored strip edge (lowered 5pt it leaves the 5pt gap on the other side of the strip). The upright extent itself is word-vertical-inline-picture-upright-extent. Inline charts (c:chart graphic frames in wp:inline) belong to the same class: Windows Word 16.0.20625 controls (chart1 set CH1, three documents: body paragraphs in compatibility modes 15 and 14 and table cells with zero cell margins in mode 15; Times New Roman 10pt; 40pt-wide charts of 16pt and 30pt; run position -5, 0 and +5pt; the chart alone, between text and beside a 30pt DrawingML picture lowered 5pt) measure exact 12, 24 and 48pt lines: every line advances by its authored height, the text baseline lies 0.8 x height below the line top, and the chart-space box ends exactly position above that baseline (within the 0.1pt PDF precision), the same in both modes, for charts far taller than the line and on lines carried to the next page. In body paragraphs the chart is clipped to the line box (a 30pt chart in a 12pt line shows only the 12pt line band); in table cells it is not (a chart lowered 5pt in a 24pt line paints 0.2pt below the line). Library scope: lines without a wrap-conditioned origin (the text rule records a narrow side-gap counterexample there); a chart\'s exact-line position and clipping apply in horizontal lines without inline math (vertical, automatic and atLeast lines retain their established placement); math keeps its established placement, and WPS drawing shapes take the baseline but stay unclipped (their clipping was not measured).',
});

/** ECMA-376 §17.3.1.33 fixes an exact line's height and describes clipping
 * of too-large text and centering of too-small text; Word does not centre. */
export const WORD_EXACT_LINE_BASELINE = defineCompatibilityRule({
  id: 'word-exact-line-baseline',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'exact-line-baseline-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Word puts the baseline four fifths of the authored exact height below the line top across the measured horizontal line classes. Windows Word 16.0.20625 controls (line1 set L1a, nine documents: Noto Sans/Noto Sans JP, Times New Roman/MS Mincho and Arial/Yu Gothic; no grid and a 20pt lines grid in compatibility mode 15, no grid in mode 14) measure exact 6, 8, 10, 12, 18, 24, 36, 48, 72 and 96pt lines holding 9pt plain text, 24pt text, bold, italic, underline, highlight, a run border, a superscript run, a run raised 3pt, 9pt and 18pt runs together, 9pt text over an 18pt paragraph mark, East Asian text alone and after Latin text, a numbered item, a tab with a PAGE field and every line of a wrapped paragraph: every baseline lies 0.8 x height below the line top (within the 0.1pt PDF precision), including text far taller than the line, which overhangs it unclipped. A paragraph border pushes the line down by its top border and spacing only (4/5 below the line top that follows the border). Corpus Windows exports agree for 12/8, 24/9, 24/24 bold, 63.5/9 and 96/9pt Noto Sans lines and for lines beside square-wrapped floats. Earlier controls: WORD_SPECIFIED_TEXT_LINE_BOX (#1674, six Latin faces, exact 12-30pt), #1884 numbered items, #1885 ruby lines (exact 18pt; the guide overhangs the line top) and WORD_INLINE_OBJECT_EXACT_LINE (objects of any height, every story, vertical sections). The exact advance itself is the authored height (§17.3.1.33); this rule places only the baseline. Library scope: horizontal Word line boxes (DOCX and binary DOC) and the centred axis in mode-15 tbRl and tbLrV text sections (WORD_VERTICAL_LINE_CENTRED_BOX). Turned text boxes and cells keep their established exact-line policy. A line that a wrapped drawing or table narrows keeps the baseline: Windows PDF controls in modes 14 and 15 have exact 20pt lines beside a header\'s square box 16pt below their tops, and an exact line of 680pt, crossed by a square box 8pt high in its middle, where it stands without the box. In a vertical section only lines clear of floats were measured. Lines holding inline math, which WORD_INLINE_OBJECT_EXACT_LINE does not measure, keep the rules they had (that rule when the line also holds a picture or shape, the four-fifths partition of a measured exact ruby line, otherwise the centred box), and another producer\'s fixed lines (LibreOffice line boxes) keep their own.',
});

/** Baseline offset below the line top under WORD_EXACT_LINE_BASELINE, or
 * undefined when the line is not an exact line. */
export function wordExactLineBaselineOffsetPt(lineSpacing: LineSpacing | null | undefined): number | undefined {
  void WORD_EXACT_LINE_BASELINE;
  return lineSpacing?.rule === 'exact' && lineSpacing.value > 0 ? lineSpacing.value * 4 / 5 : undefined;
}

/** WORD_INLINE_OBJECT_EXACT_LINE gate: an exact line with inline objects keeps
 * the four-fifths baseline of an exact text line. */
export function wordInlineObjectExactLineApplies(input: Readonly<{
  lineSpacing: LineSpacing | null | undefined;
  wrapOrigin: boolean;
  hasInlineObject: boolean;
}>): boolean {
  void WORD_INLINE_OBJECT_EXACT_LINE;
  const spacing = input.lineSpacing;
  return input.hasInlineObject && !input.wrapOrigin
    && spacing?.rule === 'exact' && spacing.value > 0;
}

/** WORD_INLINE_OBJECT_EXACT_LINE: in a vertical section an object of an exact
 * line hangs from the line top (moved by its run position) instead of standing
 * on the baseline. */
export function wordInlineObjectExactLineHangsFromTop(exactObjectLine: boolean, vertical: boolean): boolean {
  void WORD_INLINE_OBJECT_EXACT_LINE;
  return exactObjectLine && vertical;
}

/** WORD_INLINE_OBJECT_EXACT_LINE: in a tbLrV line a clipped DrawingML
 * picture hangs from the mirrored strip edge (VML follows the line). */
export function wordInlineObjectExactLineReflectsClipped(clipped: boolean, blockReflectedLine: boolean): boolean {
  void WORD_INLINE_OBJECT_EXACT_LINE;
  return clipped && blockReflectedLine;
}

/** WORD_INLINE_OBJECT_EXACT_LINE: a DrawingML inline picture or chart is
 * clipped to its exact line box (outside table cells and text boxes); a VML
 * picture is not. */
export function wordInlineObjectExactLineClips(origin: 'drawingml' | 'vmlStaticTextbox' | undefined): boolean {
  return origin === 'drawingml';
}

export const WORD_EMPTY_MARK_ASCII_FACE = defineCompatibilityRule({
  id: 'word-empty-mark-ascii-face',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'empty-mark-face-matrix',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'An empty paragraph has no character from which ECMA-376 §17.3.2.26 could select a font slot. Windows Word 16.0.20527 controls (368 rows: three empty paragraphs per case, mark ascii Century/Times New Roman/Arial x eastAsia MS Mincho/Yu Mincho x 10.5/12pt x eastAsia language ja-JP or en-US x hint eastAsia or none, documents with and without East Asian text, with and without a lines docGrid, compatibility modes omitted and 15) give every off-grid empty line the single-line height of the ascii face (1.15 em for Times New Roman/Arial, 1.2 em for Century), never the East Asian face, whatever the hint, language or document scripts; under a lines docGrid every case takes the grid pitch. A separate 24-case Windows page-edge matrix in modes 14 and 15 (11pt marks, 16.4pt pitch; ascii/eastAsia Times New Roman/MS Mincho, Arial/Yu Mincho and MS Mincho/Arial; 15, 15.5, 16.35 and 16.4pt remaining) shows that the ascii face also owns the content box used for grid page-edge admission: only the MS Mincho ascii mark with 15pt remaining moves to the next page; swapping MS Mincho into the eastAsia slot does not. A Windows Word export of a real off-grid mode-15 document agrees for SimSun/zh-CN marks with hint eastAsia, including empty table-cell paragraphs and the empty paragraph after a table. The real 20pt-grid document that once appeared to contradict the page-edge matrix does not: its Times New Roman mark box fits only because a preceding vertically merged table row ends about 0.5pt higher than in Word (an unrelated table-height difference); with Word\'s position the same box no longer fits. Inline object runs are outside this rule.',
});

/** ECMA-376 §17.6.5 and §17.3.1.32 define a line grid's pitch but not how
 * many cells an empty paragraph mark taller than one pitch takes. */
export const WORD_EMPTY_MARK_DESIGN_GRID_CELLS = defineCompatibilityRule({
  id: 'word-empty-mark-design-grid-cells',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'empty-mark-grid-cells',
    application: 'Microsoft Word',
    version: '16.0.20527 and 16.0.20625',
    platform: 'Windows',
  },
  description: 'On a lines docGrid an empty paragraph mark with single automatic spacing (other spacing: WORD_GRID_SPECIFIED_LINE_CELLS) takes the smallest whole number of cells that holds the single line of its ascii face (WORD_EMPTY_MARK_ASCII_FACE): ceil(single line / pitch) pitches, at least one. Windows Word controls, two empty marks per case, compatibility mode 15: Noto Sans JP marks, whose OS/2 Far East code-page class gives a 1.3 x usWin single line of 1.882 em, take two cells at 10, 11, 12 and 18pt on an 18pt pitch and at 12 and 13pt on a 20pt pitch. The same marks off the grid are exactly one single line high (11, 12 and 13pt Noto Sans JP: 20.7, 22.55 and 24.47pt). Word for Mac exports of the same files agree. Windows Word 16.0.20625 yugrid1 controls (empty marks of 8-24pt between Times New Roman 8pt markers, 18pt pitch, useFELayout off) agree at every size: Yu Mincho (1.673 em, 1.3 x usWin) takes one cell up to 10.5pt, two from 11pt and three from 22pt in mode 15 and in mode 14; MS Mincho (1.3 em) takes one cell up to 12pt and two from 14pt; Calibri (1.221 em) one up to 14pt and two from 16pt. Library scope: the face must supply an admitted design single line (a parsed resource or a reference profile); a Canvas-measured box cannot establish the design height and keeps the established one-cell floor, as for visible text (WORD_LATIN_DESIGN_GRID_CELLS). Marks on the East Asian grid path (word-east-asian-grid-line-allocation; there a Latin face without an admitted line counts from its measured box, as Latin text does), picture-bullet marks and another producer\'s grid boxes (LibreOffice line boxes) keep their own counting. A paragraph that holds only an anchored drawing is as high as its mark alone (WORD_ANCHOR_LINE_HEIGHT): Word gave such a 12pt Noto Sans JP mark two 18pt cells like its empty neighbour.',
});

/** ECMA-376 §17.3.1.33 sizes a line from its contents but does not say what a
 * tab, which draws no glyph, contributes beside the paragraph mark. */
export const WORD_TAB_ONLY_LINE_MARK_HEIGHT = defineCompatibilityRule({
  id: 'word-tab-only-line-mark-height',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'tab-only-line-mark',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'A line that holds only tabs takes the box of the character that ends it, and the tabs\' own run properties do not count: the paragraph\'s last line is as high, and has the same baseline, as the line of an empty paragraph with the same mark. A line that a wrap ends has no such character and takes the line of its tabs\' run. Windows Word controls, Calibri tabs and marks of 11 and 20pt in both combinations, one parameter each: compatibility modes 12, 14 and 15 agree in every case, off the grid and on an 18pt lines grid, under automatic single and 1.5, exact 20pt and atLeast 18pt spacing, for w:tab and w:ptab, and for a last line that follows a wrapped line of text or of tabs. 11pt tabs before a 20pt mark: 24.37pt (13.45pt the other way round), 36.61pt at 1.5, 36pt on the grid. 18 tabs of 11pt that wrap before a 20pt mark: 13.45 + 24.37pt. Exact spacing fixes the height for all of them. A manual break is such a character too: 11pt tabs before a 20pt break take the 20pt line. 24pt tabs before a 12pt break take the 12pt line. A line that a float splits is one line; Word was not measured there. Nor was a line of tabs that a page or column break ends, or whose paragraph mark is hidden: the mark does not end it, and its tabs keep their em boxes. Ruby and tabs in one paragraph were not measured either; ruby raises its own line only (WORD_RUBY_LINE_HEIGHT), so a line of tabs beside it follows this rule. A list number or picture on the line still takes part in it. LibreOffice line boxes keep the tab portion\'s own box (LIBREOFFICE_FONT_LINE_BOX).',
});

/** ECMA-376 §17.3.3.1 lets a manual break start a new line and does not say
 * how high a line is that holds only a break, or that a final break leaves empty. */
export const WORD_TRAILING_BREAK_LINE_HEIGHT = defineCompatibilityRule({
  id: 'word-trailing-break-line-height',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'trailing-break-line-height',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The empty line that a final manual break opens holds only the paragraph mark and is as high as the line of an empty paragraph with that mark; the run of the break does not count. Windows Word controls, modes 11, 12, 14 and 15 with equal results, 59 paragraphs each: Arial text, break and mark of 12 and 24pt in five combinations and a mark of 18pt, a break after text, two breaks after text and a break alone, automatic 1, 1.15 and 2; 12pt text and break before a 24pt mark end in a line of 27.6pt, 24pt ones before a 12pt mark in one of 13.8pt. Times New Roman and Courier New runs or marks and exactly 20pt agree. A line that holds only a break is as high as a character of the break\'s run, and beside text the break does not count. Windows Word controls of the break\'s run, modes 14 and 15 with equal results, 70 paragraphs each, 12pt Arial text: the font of the ascii slot and the size count (sz, or szCs under w:rtl or w:cs), for w:br and w:cr, in a tracked insertion and in a field result, as the first line and between two lines; the other font slots, w:hint, bold, caps and w:vertAlign do not, and a hidden break makes no line. A 24pt break takes 27.6pt before 12pt text, a 6pt one 6.9pt, a 24pt Meiryo one 46.8pt, 70.2pt at 1.5. A raise by w:position adds to the line what the descent of the face does not hold, as for a mark (word-mark-position-line-height), and lowering changes nothing. Library limits: Word multiplies that addition too under an automatic multiple, and a line of spaces before a break takes the break\'s size there; here the first stays single and the second keeps the line of the spaces. A model that gives no font for the break takes that of the nearest text of the paragraph before the break, else after it, else the paragraph\'s own.',
});

/** ECMA-376 §17.3.1.33 sizes a line from its contents but does not say what a
 * tab, which draws no glyph, contributes beside text. */
export const WORD_TAB_BESIDE_TEXT_LINE_HEIGHT = defineCompatibilityRule({
  id: 'word-tab-beside-text-line-height',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'tab-beside-text-line',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'A tab adds nothing to a line that holds text or a picture, before or after it: neither its size nor its w:position counts, and the line is as high, with the same baseline, as without the tab. Windows Word controls, 10pt Arial, automatic 1 and 1.15, at least 10 and 30pt, exactly 20pt, off the grid and on an 18pt lines grid, 2392 cases: tabs moved by 0, 3, 6, 12, -3, -6 and -12pt before unmoved, equally moved and otherwise moved text, two such tabs, a 16pt tab, and a tab after a picture, moved or not (490 cases per document; also in the page header), and tabs of 6 to 24pt before, between and after 10pt text, before 12pt text, beside a space and beside a picture lower than the line. Modes 14 and 15 agree but for one form, which this rule does not follow: in mode 14 a tab before a picture on a line without text gives the line its own size. A line of tabs alone has its own rule (WORD_TAB_ONLY_LINE_MARK_HEIGHT). LibreOffice line boxes keep the tab portion\'s own box (LIBREOFFICE_FONT_LINE_BOX).',
});

/** ECMA-376 §20.4.2.3 takes a floating object out of the text and does not say
 * what its anchor contributes to the line that holds it. */
export const WORD_ANCHOR_LINE_HEIGHT = defineCompatibilityRule({
  id: 'word-anchor-line-height',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'issue-2545-anchor-line-height',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'The anchor of a floating object gives the line that holds it no height: the anchor\'s own run properties never count. Beside text the line is that of the text; the last line of a paragraph that holds only anchors, or anchors and tabs (word-tab-only-line-mark-height), is as high as the line of an empty paragraph with the same paragraph mark. Windows Word controls in mode 15, one parameter each, a wrapNone picture. Calibri anchor runs of 8, 11 and 24pt and an MS Mincho one before an 11pt Calibri mark: 13.45pt off the grid and 18pt on an 18pt lines grid, the empty paragraph; an 11pt anchor before marks of 8pt, 24pt and MS Mincho 11pt: those marks\' empty paragraphs. A 24pt anchor beside an 11pt tab or 11pt text, and an 11pt anchor and text before a 24pt mark, take 13.45pt. A 24pt anchor before an 11pt mark at 1.5 lines, atLeast 20pt and exactly 20pt takes the line of the 11pt mark. A picture with square or top-and-bottom wrapping gives the same single line in the body and in a header, modes 14 and 15. A line of anchors before a manual, page or column break, or in a paragraph whose mark is hidden, was not measured and keeps the anchors\' run, as does one in a ruby paragraph. LibreOffice line boxes off a grid are left alone.',
});

/** Observed outer-run leading selection is bounded to mode-15 box-only body
 * paragraphs. The caller additionally admits only horizontal off-grid root
 * body flow; other stories, mixed text and legacy modes keep their old route. */
export function wordInlineDrawingRunLeadingApplies(
  compat: Pick<DocxCompatProfile, 'inlinePictureAutoLeading'>,
  paragraph: Readonly<{
    lineSpacing?: Readonly<LineSpacing> | null;
    numbering?: unknown;
    framePr?: unknown;
    runs: readonly InlineObjectRunFacts[];
  }>,
): boolean {
  return compat.inlinePictureAutoLeading && !paragraph.numbering && !paragraph.framePr
    && paragraph.lineSpacing?.rule === 'auto' && paragraph.lineSpacing.value > 1
    && paragraph.runs.length > 0
    && paragraph.runs.every(isInlineDrawingRun);
}

type InlineObjectRunFacts = Readonly<{
  type: string; anchor?: boolean; inline?: boolean; resourceKind?: string; anchorAcquisitionInput?: unknown;
}>;

/** An inline picture or drawing shape run; the placeholder of an unavailable
 * inline picture is its picture. */
export function isInlineDrawingRun(run: InlineObjectRunFacts): boolean {
  return (run.type === 'image' && run.anchor !== true)
    || (run.type === 'unavailableDrawing' && run.resourceKind === 'image' && run.anchorAcquisitionInput === undefined)
    || (run.type === 'shape' && run.inline === true);
}

/** Word-observed inline-picture projection of ECMA-376 §17.3.1.33. */
export function wordInlinePictureAutoLineHeightPx(
  naturalUnionPx: number,
  textSinglePx: number,
  multiple: number,
): number {
  void WORD_INLINE_PICTURE_AUTO_LEADING;
  return naturalUnionPx + textSinglePx * (multiple - 1);
}

/** Windows-adjudicated Word automatic line allocation. OS/2 code-page bits
 * 17–20 select 1.3 × usWin, with added leading split equally above/below.
 * Historical Mac 16.112.4 synthetic controls established the code-page class
 * (independent of Latin cmap) but used hhea; Windows 16.0.20430 Yu/equal-box
 * controls select usWin instead (see the shared projection and the grid/specified-line rules).
 * Clear bits retain signed hhea leading. ECMA-376 §17.3.1.33 defines the
 * multiplier, not this table choice. Missing usWin declines the FE projection. */
export function wordOpenTypeAutoLineRatios(metrics: Readonly<{
  unitsPerEm: number;
  hheaAscent: number;
  hheaDescent: number;
  hheaLineGap: number;
  winAscent?: number;
  winDescent?: number;
  farEastCodePage: boolean;
}>): Readonly<{
  lineHeightRatio: number;
  designAscentRatio: number;
  designDescentRatio: number;
}> | null {
  return officeOpenTypeAutoLineRatios(metrics);
}

const GRID_CELL_TOLERANCE = 1e-9;

/** Whole line-grid cells (§17.6.5) that hold `heightPx`, at least one. A
 * height equal to a whole number of pitches takes exactly that many: the
 * product of a design ratio and a font size carries binary rounding (9pt x
 * 1.3 = 11.700000000000001 against an 11.7pt pitch), so the quotient is
 * compared with a tolerance far below one twip of any real pitch. */
export function wholeGridCells(heightPx: number, pitchPx: number): number {
  return pitchPx > 0 ? Math.max(1, Math.ceil(heightPx / pitchPx - GRID_CELL_TOLERANCE)) : 1;
}

/** The extent of {@link wholeGridCells} cells, rounded once to a millionth of
 * a point (far below a twip) so that every pagination comparison sees the
 * same exact multiple: 3 x 18.35 is 55.050000000000004 in binary arithmetic,
 * against 55.05pt of available body. */
export function wholeGridExtent(heightPx: number, pitchPx: number): number {
  return gridCellsExtent(wholeGridCells(heightPx, pitchPx), pitchPx);
}

/** `cells` pitches, rounded as in {@link wholeGridExtent}. */
export function gridCellsExtent(cells: number, pitchPx: number): number {
  return Math.round(cells * pitchPx * GRID_EXTENT_RESOLUTION) / GRID_EXTENT_RESOLUTION;
}

const GRID_EXTENT_RESOLUTION = 1e6;

export function wordEastAsianGridLineCells(
  naturalHeightPx: number,
  pitchPx: number,
): number {
  return wholeGridCells(naturalHeightPx, pitchPx);
}

export function wordFarEastSingleLinePx(
  intendedSinglePx: number,
  emPx: number,
): number {
  return intendedSinglePx > 0
    ? intendedSinglePx
    : emPx * WORD_FAR_EAST_SINGLE_LINE_FACTOR;
}

/** Compatibility projection governed by
 * {@link WORD_USE_FE_LAYOUT_INHERITED_GRID_MINIMUM}. */
export function wordUseFeLayoutInheritedGridHeightPx(
  allocatedCellHeightPx: number,
  pitchPx: number,
  inheritedMultiple: number,
): number {
  return Math.max(allocatedCellHeightPx, pitchPx * inheritedMultiple);
}

export function wordDegenerateLineSpacingIsSingle(
  rule: string,
  value: number,
): boolean {
  return (rule === 'exact' || rule === 'auto') && value <= 0;
}

export const WORD_LATIN_DESIGN_GRID_CELLS = defineCompatibilityRule({
  id: 'word-latin-design-grid-cells',
  evidence: { kind: 'office-observation', syntheticFixtureId: 'float-grid-picture-origin',
    application: 'Microsoft Word', version: '16.113.2', platform: 'macOS 27.0' },
  description: 'Issue #1674 modes 14/15 controls reserve 20/40/40pt for 10/20/30pt Arial single lines on a 20pt grid, including a preceding 20pt line. No-grid and snap-off controls retain natural advances. Latin text in a Far East face counts the same way: Yu Mincho (1.673 em) of 20 and 30pt takes 40 and 60pt on the 20pt grid. Apply whole-cell counting only to visible text of a face with an admitted design single line. Native fallback boxes, ruby, explicit multiples and atLeast spacing follow WORD_GRID_SPECIFIED_LINE_CELLS; empty marks count cells under WORD_EMPTY_MARK_DESIGN_GRID_CELLS, exact lines do not snap and take WORD_EXACT_LINE_BASELINE, and WORD_SPECIFIED_TEXT_LINE_BOX owns the atLeast and grid auto=1 boxes of its gated ordinary Latin class. Windows Word 16.0 build 16.0.20430 retest is consistent within the tested subset; see the officeObservations entry for this rule in scripts/docx-compatibility-microsoft-evidence.json for values and evidence limits.',
});

export function wordLatinDesignGridSingleHeight(natural: number, pitch: number, admittedDesign: number): number {
  // The admitted face controls only its own whole-cell reserve. Other fonts,
  // inline objects and baseline displacements still own their natural extent
  // (§17.3.1.33); admission of one run must not shrink any peer's line box.
  const cellsPt = admittedDesign > 0 ? wholeGridExtent(admittedDesign, pitch) : pitch;
  // A natural extent within the cell tolerance of the whole cells is that
  // allocation (the design height itself carries the same binary rounding).
  return natural > cellsPt && wholeGridExtent(natural, pitch) > cellsPt ? natural : cellsPt;
}

export const WORD_AT_LEAST_LINE_LEADING_BEFORE = defineCompatibilityRule({
  id: 'word-at-least-line-leading-before',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'at-least-line-leading-before',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Where an atLeast minimum decides a horizontal line\'s height, the space it adds lies above the line\'s normal box: off the grid the single line, on an active grid its whole cells. The text keeps its place in that box, so its baseline does not move away from the line\'s bottom. ECMA-376 Part 1 section 17.3.1.33 gives only the height. Windows Word controls, 11pt Calibri text beside a 20pt mark, atLeast 18pt, no grid, modes 12, 14 and 15 alike: the baseline is 15.04pt below the line top, its natural 10.47pt ascent plus the whole 4.57pt; centring it would give 12.75pt. Windows Word exports of existing documents show the same steps from and to neighbouring lines for East Asian, Latin and mixed text, in table cells and on a grid. This extends the homogeneous Latin class of WORD_SPECIFIED_TEXT_LINE_BOX and matches ruby (WORD_RUBY_LINE_ASCENT) and vertical lines (WORD_VERTICAL_LINE_CENTRED_BOX). A line of inline pictures follows it too, horizontal and tbRl alike: atLeast 45pt puts the 9pt over the two cells of a 20 to 34pt picture before it (WORD_INLINE_OBJECT_GRID_LINE_ALLOCATION controls). Not covered: vertical text lines on a grid, lines of a ruby paragraph without ruby, lines a float conditions (the side-gap counterexample of WORD_SPECIFIED_TEXT_LINE_BOX) and turned containers keep the centred box; LibreOffice line boxes follow their own rule.',
});

export const WORD_SPECIFIED_TEXT_LINE_BOX = defineCompatibilityRule({
  id: 'word-specified-text-line-box',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'specified-spacing-anchor-free-host-font-grid-matrix',
    application: 'Microsoft Word',
    version: 'export build unrecorded (16.113.3 installed at measurement)',
    platform: 'macOS 27.0',
  },
  description: 'The broader horizontal exact-line class is covered by WORD_EXACT_LINE_BASELINE. This rule retains the atLeast and grid auto=1 boxes; the exact results below are earlier evidence. Issue #1674: 636 printing-PDF pages, modes 14/15, no grid and 20pt lines/linesAndChars grids, Arial/Times New Roman/MS Mincho/Yu Mincho/Verdana/Calibri Latin glyphs. Exact 12/20/24/30pt lines put the baseline four fifths down the authored line, independent of the 10pt visible face or zero/one/two hosts; 30pt visible-text and 30pt-host diagnostics distinguish font ascent, centering and host-height hypotheses. Off-grid atLeast 24/40pt retains the normal design descent and places added leading before the normal line box. Grid-atLeast uses the same centered normal-cell box as explicit auto=1, with minimum leading before that box: 24pt minima remain 24pt for 10pt visible text, while oversized 30pt normal boxes reserve 40pt/60pt. A same-face floating host does not enlarge the admitted visible-text box, including the measured 30pt hosts. Independent readback of the complete source-bound matrix establishes these allocations and baselines. Fresh Word 16.113.3 mode-15 Arial-10pt controls with 13 lines, a 20pt grid, 40pt minima, three preceding-line phases, grid/snap-off/exact controls and line anchors distinguish device projection from layout: twelve text steps total exactly 480pt, with alternating 40.08/40.08/39.84pt or rotations, and anchors retain exact point advances. Do not accumulate the printing cadence or round the authored minimum to a grid-cell multiple. Explicit auto=1 diagnostics on an active grid use the same normal grid box; off-grid diagnostics already agree with the established path, which is preserved. PDF coordinates/font sizes are quantized to 0.24pt; this is export precision, not a layout correction. The exact-height evidence interval is 12 through 30pt; smaller captions do not isolate baseline placement from accumulated printing cadence, and heights outside this interval retain the established path. Scope is homogeneous regular unpositioned undecorated Latin text and matching paragraph-mark face/size with an admitted authored reference profile and a native or positively loaded installed Office local() face. Registered local aliases retain the authored family from the resolver; Application-provided SFNT, CSS, embedded, Google and substitute resources remain outside the evidence. The atLeast and grid boxes of lines beside a float are also excluded: a narrow side-gap Office counterexample has a different physical partition, so this round does not isolate their baseline from the wrap origin (exact lines: WORD_EXACT_LINE_BASELINE). Admission is paragraph-wide: a mixed-script or decorated continuation paragraph cannot switch contracts on its ASCII-only undecorated physical lines. Mixed scripts/font axes/faces/sizes, differing paragraph marks, decorated/hyperlink text, transformed text, ruby, inline objects, numbering and resource/fallback faces are unmeasured and retain the established path. Windows Word 16.0 build 16.0.20430 retest: Exact-height baseline offsets retain four fifths of the line. Yu Mincho no-grid atLeast 24pt with 10pt text has a 19.20pt baseline offset from paragraph shading top versus 20.16pt in the retained Mac PDF. Oversized 30pt text atLeast 24pt advances 50.16pt versus 42.96pt; 20pt auto1 diagnostics advance about 33.4pt versus 28.7pt. Adjudication (2026-10-16): read the selected host face tables and use the Windows result when identical vertical data yields different Office output. The tested Mac Office and Windows PDF Yu Mincho faces have hhea=(1802, -455, 1024), usWin=(2038, 598), UPM=2048. Windows matches 1.3 times usWin: 30pt atLeast 24pt advances 50.20pt with baseline offset 35.65pt; 10pt atLeast 24pt has offset 19.15pt, within 0.24pt PDF precision. The Mac hhea result remains historical evidence, not the selected policy. No viewer-OS or font-name selector is used. This establishes the tested regular static faces, not arbitrary Office versions, variable fonts or fallback resource identity. Windows Word 16.0 build 16.0.20430 #1884 controls (Arial 10pt and Times New Roman 12pt text; exact 12/18/30pt, atLeast 18/30/60pt; 6-20pt Symbol bullets and Arial numbers) extend the class to numbered lines and to paragraph marks of another face at the same size, including an East Asian mark slot: plain, numbered and empty items all keep four fifths of an exact line and the text descent above the bottom of an atLeast line. A taller first-line marker joins the atLeast normal box by its ascent over the text descent (paragraph-measure.ts).',
});

/** Word observation, not the normative centered-text rule: ECMA-376
 * §17.3.1.33 defines exact/atLeast units and describes bottom placement/clipping
 * for too-small lines and centering for too-large lines. [MS-OI29500]
 * §2.1.60 discusses style-hierarchy spacing but supplies no baseline formula.
 * Exact lines take WORD_EXACT_LINE_BASELINE instead. For atLeast and grid
 * auto=1 lines the measured Word output places the normal box as below;
 * §17.6.5 non-exact normal boxes retain whole-cell grid leading.
 * Unsupported classes are declined by specifiedTextLineMetrics beside its gate. */
export function wordSpecifiedTextLineMetrics(input: Readonly<{
  rule: string; value: number; descentPt: number;
  singlePt: number; pitchPt: number | null;
}>): Readonly<{ advancePt: number; baselineOffsetPt: number }> {
  void WORD_SPECIFIED_TEXT_LINE_BOX;
  const normalPt = input.pitchPt !== null && input.pitchPt > 0
    ? wholeGridExtent(input.singlePt, input.pitchPt)
    : input.singlePt;
  const advancePt = input.rule === 'atLeast' ? Math.max(input.value, normalPt) : normalPt;
  return {
    advancePt,
    baselineOffsetPt: advancePt - (normalPt - input.singlePt) / 2 - input.descentPt,
  };
}

export const WORD_WIDE_LINE_STARTS_AT_EDGE = defineCompatibilityRule({
  id: 'word-wide-line-starts-at-edge',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'wide-line-alignment-matrix',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'ECMA-376 §17.18.44 aligns a centred or right-aligned line between the text extents and does not say where a line wider than them stands. Word starts it where a left-aligned line starts, so that it runs out at its end only. LibreOffice does the same (headless PDF export of a text document with frames in the line 8, 10.5 and 12cm wide in a text and a table cell of 10cm, centred, right and left). Windows Word controls in modes 14 and 15, without a grid and on a linesAndChars grid: an inline shape 280, 298.5, 310 and 340pt wide in a line of 300pt, centred, right and left, with indents of 20pt at both sides, at the right, on the first line and hanging, and in a table cell 300pt wide. A closing mark that hangs past a centred line (WORD_JUSTIFICATION_PUNCTUATION_HANG) counts as part of the line: the full line before it stays at the edge, on a right-aligned line too (controls of a full line and a closing mark in modes 11, 12 and 14). Not measured: right-to-left lines and unwrapped text boxes, which keep running out at both sides, and left-to-right lines ending in right-to-left text whose line-end spaces stay inside the line, which follow this rule with those spaces counted.',
});

/** {@link WORD_WIDE_LINE_STARTS_AT_EDGE}: no line starts before `startPt`. */
export function wordAlignedLineOffsetPt(alignedPt: number, startPt: number): number {
  return Math.max(alignedPt, startPt);
}

/** How {@link WORD_LINE_END_JUSTIFICATION} justifies a line of a justified paragraph:
 * at its gaps ('word'), by an equal advance after every character
 * ('character'), at its gaps or else centred ('word-or-centre'), or not at all.
 * Soft-wrapped lines keep the paragraph's ordinary justification. */
export function wordLineEndJustification(
  input: Readonly<{ alignment?: string; isLastLine: boolean; stretchLastLine?: boolean;
    doNotExpandShiftReturn?: boolean; lineEndJustificationBeforeMode15?: boolean; endsAtHardBreak?: boolean }>,
  endsWithBreak: boolean,
): 'word' | 'character' | 'word-or-centre' | null {
  if (!endsWithBreak && !input.isLastLine) return 'word';
  // A line ended by a page or column break is justified like a soft-wrapped
  // line before compatibility mode 15 and like a final line from mode 15;
  // doNotExpandShiftReturn does not apply to it.
  const hardBreak = !endsWithBreak && input.endsAtHardBreak === true;
  if (hardBreak && input.alignment !== 'distribute') {
    return input.lineEndJustificationBeforeMode15 === true ? 'word' : null;
  }
  if (input.alignment === 'distribute' || (input.alignment === undefined && input.stretchLastLine)) {
    return input.lineEndJustificationBeforeMode15 === true ? 'character' : 'word-or-centre';
  }
  if (!endsWithBreak || input.doNotExpandShiftReturn === true) return null;
  return input.alignment === 'thaiDistribute' && input.lineEndJustificationBeforeMode15 !== true
    ? 'character'
    : 'word';
}

/** Source-bound Word controls: fixed/proportional selected faces, first-owner
 *8/12/20pt, language defaults and second-owner formatting seams. */
export const WORD_FIRST_OWNER_CLOSING_PAIR_ADVANCE = defineCompatibilityRule({
  id: 'word-first-owner-closing-pair-advance',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'kerned-punctuation-pairs',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'Two adjoining full-width punctuation marks close by half a cell in Word exactly when w:kern applies to the runs of both (§17.3.2.19, the font size at or above the threshold); otherwise both keep their cells. The half is the blank between their inks: half the cell of the first mark after a closing bracket, stop or comma, and half the cell of the second after an opening bracket or ・：； (12 pairs cut by a run boundary, with 1 pt of spacing on one side, sizes 18 and 9 or 10.5 and 9 pt and two faces, modes 14 and 15). Windows Word controls, one property changed at a time (MS Mincho 12 pt, 20 files, about 3,600 lines): kerning on one run only, or a threshold of 12.5 pt at 12 pt, closes nothing. With kerning the pairs 。」 、」 」、 」「 ）（ close alike in modes 12, 14 and 15; without characterSpacingControl, with doNotCompress and with both compressing values; in left, centred, right, justified, distributed and Thai lines; in table cells, turned cells (tbRl, btLr), text boxes, headers and vertical pages; without a grid and with lines and linesAndChars grids; across formatting seams, hyperlinks, fields and bookmarks, and beside a soft hyphen or ruby. Only lowKashida keeps the full cells. In Japanese the pairs that close are any bracket, stop, comma or ・：； before an opening bracket, and a closing bracket, stop or comma before another of them or ・：；. Open before closing, open before 、・：, ・：； before anything but an opening bracket, 〖〗〘〙〝〟 and pairs with ！？…―～〜々ー／＝％ or an ideographic space keep their cells. Simplified Chinese closes the same five pairs as Japanese; traditional Chinese (zh-TW, zh-HK), whose stops stand in the middle of the cell, keeps 。」, 。） and 、」 but closes 、「, ，「 and ：「; the same pairs close beside Han characters as beside kana (ten pairs in SimSun, MS Mincho and Meiryo, zh-CN, zh-TW and zh-HK); English and French close only bracket before bracket; Korean none. In a pair of two languages each mark counts in the language of its own run. Half a cell includes the half of the run spacing (6.5 of 13 pt at 1 pt) and of the grid delta, and of both spacings where WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH doubles it (7 of 14 pt at 1 pt, 8.5 of 17 pt at 2.5 pt; four faces, modes 14, 15 and none, charSpace none, -1161 and 4096). A face closes its pairs exactly when its 「 is as wide as its ideographic cell, and both faces of a pair have to: 18 self-made faces with every cell full but one group (「」, 「, 」, 、。, ・, （）, ．，, ：, 【】, kana), another average width or another PANOSE proportion, embedded in the documents, and 17 installed ones, twelve pairs each. With a 「 of 0.5 em, or 「 and 」 of 0.98 em, nothing closes, not even ）（ or 】【 with full cells, nor either order of such a face and MS Mincho; every other change leaves the pairs closing. So Meiryo UI and Yu Gothic UI, whose brackets are partly full, close none, like MS PMincho, MS PGothic, MS UI Gothic, BIZ UDPGothic, UD Digi Kyokasho NK and Malgun Gothic, while MS Mincho, MS Gothic, Yu Mincho, Yu Gothic, Meiryo, BIZ UDGothic, UD Digi Kyokasho N and NP, SimSun, DengXian, Microsoft YaHei (UI), Microsoft JhengHei UI and PMingLiU do. Not followed: a face with a full 「 and another narrow mark, which no installed one has, where Word closes a narrow first mark to half an em or by half an em; and ）： in Yu Gothic UI, which Chromium closes by itself and Word does not. A line end between the two marks undoes the closing, with one exception: a closing bracket, stop or comma before an opening bracket keeps its half there below mode 15 (」「, 、「, ・「 and 「「 after ten cells, the line 2 pt wider at each step, modes 14 and 15; 」「 leaves 126 pt needed for eleven cells in mode 14 and 132 in mode 15, ・「 132 in both). The closed half counts once: a line that overflows may still take what the marks on it have left (18 cells with two pairs admit 10 pt of overflow in mode 15 and 6 pt in mode 14, with and without kerning). Older controls w2144-pairs-{nogrid,lines,chars}-mode{none,14,15} (1,944 cases, 12 first and 18 second marks, all closed) were read as a rule without a condition; they carry no styles part, and Word kerns the text of a document without w:rPrDefault at every size (parser styles.rs undeclared_run_defaults). Not measured: medium and high Kashida, which keep their cells as in the older controls, scaled, raised, fitText and ruby base text, and right-to-left paragraphs, which keep theirs too. Not followed: a document without any w:lang closes no pair here, because its faces are not proved. A named face of the route must draw the pair and the ideographic cell, with the first mark as wide as the cell; what the platform has closed by itself (CSS Text 4 text-spacing-trim, which Canvas applies to faces with the halt or chws features, kerned or not) counts towards the half, and a full-width pair it closes against this rule is divided so that each mark is shaped alone. The adjustment feeds intrinsic width, fit, clusters and paint once.',
});

/** Paragraph edges and one-character overflow are independent authorities. */
export const WORD_PARAGRAPH_OFF_JAPANESE_LINE_EDGES = defineCompatibilityRule({
  id: 'word-paragraph-off-japanese-line-edges',
  evidence: { kind: 'regression-test', reference: 'packages/docx/src/kinsoku-off-edges.test.ts#neither hangs nor pushes the mode15 Japanese OFF closing mark under %s' },
  description: 'Observed original Japanese paragraph-OFF body controls in unset/11/12/14/15: mode15 LEFT/BOTH/distribute and Kashida/Thai alignments retain the closing mark at the next line head without hanging or pushing; pre15 LEFT/BOTH/distribute retain one hanging mark. The version distinction is observed Office compatibility, not implied by ECMA37617.3.1.16. Initial capability requires canonical ordinary single-column horizontal LTR root body, document rules originally enabled, no complete-store floats, frame/section flow, grids other than a lines or charSpace-0 lines-and-chars grid (w2144-kinoff measured those alike), custom table presence including empty, numbering/tabs, ruby, controls, transformed/protected/nontext or complex/RTL runs. Homogeneous explicit Japanese is admitted; absent EA language requires actual Kana and does not synthesize a language tag. Explicit Chinese is admitted in mode15: public specimen docx-134 (Word for Windows, zh-CN, left, 25 full-width characters fill the line) starts line 2 with the full stop, as docx-133 does for ja-JP. Windows Word control r12-tw-m15 (zh-TW, left, overflowPunct on) does the same at every measured width: a U+3001 or U+3002 that does not fit starts the next line, and with the paragraph ON the character before it moves with it. The remaining Chinese tags, whose OFF edges ECMA 17.3.1.16 frees alike, and the other alignments follow that and are not measured. Pre15 Chinese, Korean and mixed language and unmeasured placements keep previous behavior. Explicit punctuation or punctuation/kana compression with low/medium/high Kashida also retains its complete previous paragraph geometry: the existing scalar minima can allocate 6+6pt where the measured 12pt Word ON and OFF pair retains 12+12pt. Changing only the edges exposes that unresolved compression deficit. This withdraws unproved capability until the source-owned compression contract is established (#2079); it does not claim that Word ignores paragraph OFF in that class. Original controls without explicit compression remain admitted. The separately approved pre15 explicit punctuation/kana-compression Thai edge exception retains document head/tail prohibitions except the existing ten confirmed closing heads with overflow on; overflow off retains them all. Kana compression grants no additional head permissions. Head legality, tail legality and the one-character extension budget remain independent. The separate bounded edge view never supplies hanging, compression grouping, intrinsic or paint authority. Existing intrinsic paragraph-table atoms remain unchanged when the paragraph toggle is off. Word-box/partition observations do not establish all ink, source-SPACE or caret geometry.',
});

/** ECMA-376 §20.4.2.7 defines wp:extent as the object's final displayed size,
 * and §20.4.2.8 makes an inline object occupy its line like a glyph of that
 * size; neither (nor [MS-OI29500] for §§20.4.2.6-8 or §20.1.7.6) says how an
 * a:xfrm rot of the object itself changes that line box. */
export const WORD_INLINE_DRAWING_TURNED_FOOTPRINT = defineCompatibilityRule({
  id: 'word-inline-drawing-turned-footprint',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'inline-drawing-rotation-footprint',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'Word writes wp:extent of an inline drawing as its unturned size and lays it out in a base box that is the extent turned a quarter turn (cy wide, cx tall) when the object\'s own clockwise a:xfrm rot, taken modulo 360, lies in [45, 135) or [225, 315), and the authored extent otherwise. wp:effectExtent then widens that base box on its page edges as authored; Word does not derive it from the rotation or from effects. The unturned object is centred in the base box and turned about its centre, so at other angles its corners can overflow the line box and the column. Synthetic controls (a 200 x 100pt object between text on one line, Arial 11pt, A4): pictures at 0, 30, 45, 60, 90, 135, 180, 270 and -90 degrees, at 30/45/60/135 both with effectExtent 0 and with effectExtent set to the rotated bounding box; 90 degrees with flipH, flipV and both; 90 degrees with effectExtent l10 t20 r30 b40pt against the same at 0; 90 and 0 degrees with a 10pt outer shadow, with effectExtent 0 and with the shadow offset; a WPS rectangle with text at 0, 30, 45 and 90 degrees (45 also with the bounding-box effectExtent); a two-child wpg group at 0, 45 and 90 degrees. Every control matches the rule within 0.1pt in the following text position, the next line position and the object placement: 45, 60, 90, 270 and -90 are turned and 30, 135 and 180 are not; flips and shadows do not change the box. Corpus Word exports of two 90-degree inline photos agree. 225 and 315 degrees follow from the 180-degree symmetry of the turned box, not a control. Library scope: DrawingML pictures, WPS shapes and groups (an inline chart has no rotation; VML inline pictures and shapes, whose rotation is a CSS style, are unmeasured and keep the extent box).',
});

/** Projection of {@link WORD_INLINE_DRAWING_TURNED_FOOTPRINT}: whether an
 * inline drawing with this clockwise a:xfrm rotation (degrees) is laid out in
 * its quarter-turned (cy x cx) base box. */
export function wordInlineDrawingTurnsFootprint(rotationDeg: number | null | undefined): boolean {
  if (rotationDeg == null || !Number.isFinite(rotationDeg)) return false;
  const turn = ((rotationDeg % 360) + 360) % 360;
  return (turn >= 45 && turn < 135) || (turn >= 225 && turn < 315);
}

export const WORD_INLINE_ROTATED_PICTURE_LINE_CLIP = defineCompatibilityRule({
  id: 'word-inline-rotated-picture-line-clip',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'inline-drawing-rotation-footprint',
    application: 'Microsoft Word',
    version: '16.0.20527',
    platform: 'Windows',
  },
  description: 'Word clips an inline picture turned by its own a:xfrm rot to the vertical extent of its line box (line top to line bottom, including the text descent below the picture); horizontally the turned picture is not clipped and may overflow the column and the page margin. ECMA-376 does not define this clip. In the inline-drawing-rotation-footprint controls (Windows Word 16.0.20527) the PDF clip of a 200 x 100pt picture at 30, 45, 60 and 135 degrees with effectExtent 0 is the turned rectangle cut at the line top and at the line bottom 2.3pt below the picture; with effectExtent covering the turned bounding box, at 90, 270, -90 and with flips the clip is the whole picture. WPS shapes and groups at 30 and 45 degrees are not clipped. Unturned pictures (including those in exact or atLeast lines) and VML pictures are outside this rule and unmeasured. Hit testing and element bounds follow the visible, clipped outline.',
});

/** Projection of {@link WORD_INLINE_ROTATED_PICTURE_LINE_CLIP}: whether an inline
 * picture with this clockwise a:xfrm rotation (degrees) paints clipped to its
 * line box's vertical extent. */
export function wordInlinePictureClipsToLine(rotationDeg: number | null | undefined): boolean {
  return rotationDeg != null && Number.isFinite(rotationDeg) && rotationDeg % 360 !== 0;
}

/** ECMA-376 §17.3.1.33 sizes lines and Part 4 §14.11.7 (§17.18.93
 * ST_TextDirection) turns them for tbRl/tbLrV sections, but neither says
 * where upright East Asian glyphs and turned Latin text sit across a
 * vertical line, nor that its single line differs from the horizontal one. */
export const WORD_VERTICAL_LINE_CENTRED_BOX = defineCompatibilityRule({
  id: 'word-vertical-line-centred-box',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-section-line-box',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'In a tbRl or tbLrV section every text run contributes a line box centred on the line axis instead of the horizontal ascent/descent partition: upright East Asian glyphs are centred on the axis (their em box at its middle) and turned Latin text has its baseline the run face\'s (ascent - descent) / 2 tailward of it, so a line holding only Latin, only East Asian or mixed text places its axis halfway across its single line. The single line itself is the horizontal one plus one thirtieth of the run\'s em, the addition inside the Far East 1.3 x usWin multiplier for faces of that class (wordVerticalSingleLineExtraPx), in whole twips (wordVerticalSingleLinePx): Word holds line heights in twentieths of a point, and the unrounded heights over-fill a page that Word fills exactly (the Noto Sans/Noto Sans JP rules control, whose final exact 36pt column ends within 0.01pt of the block end only in twips). Automatic multiples keep the axis half a single line from the edge where the strip starts in line order and add the extra space after it, atLeast lines taller than their content put the extra space before the line, also in line order (so in a tbLrV section, whose strips are reflected, both sit on the opposite side of the strip from a tbRl line); mode-15 exact lines put the axis 0.8 of the line from the head side in both directions; line-grid lines centre the box in their cells. A tate-chu-yoko run takes the same centred box. Evidence: Windows Word 16.0.20625 PDF exports (vert1 set) of A4 sections in lrTb, tbRl and tbLrV with identical paragraphs: three East-Asian-only, three Latin-only and three mixed paragraphs at 9, 10.5 and 14pt for MS Mincho, Times New Roman/MS Mincho, Arial/MS Gothic, Century/Yu Mincho, Calibri/Yu Gothic and Arial/Meiryo (embedded as authored), with and without an 18pt line grid; auto 1/1.5/2, exact 12/18/24/36 and atLeast 12/24 paragraphs; Latin-only runs over four eastAsia faces. Vertical single lines were the horizontal ones plus 0.031-0.035 em per Latin face (Arial 10.5pt: 12.41 against 12.07pt over seven lines) and 1.3 x (usWin + 0.034 em) per Far East face (MS Mincho: 12.11, 14.12 and 18.81pt at 9, 10.5 and 14pt over eight lines, against 11.69, 13.62 and 18.17pt horizontally); every predicted line in the set lay within 0.09pt of the PDF (mean -0.01pt). The unused eastAsia face of a Latin-only run did not change its line. Upright glyph centres sat within 0.2pt of the line middle in every face; the turned Latin baseline lay 0.33, 0.34 and 0.36 em tailward of the axis for Times New Roman, Arial and MS Mincho, which the face\'s (ascent - descent) / 2 reproduces within 0.015 em, while Century (0.40 em) and Calibri (0.37 em) sit 0.02-0.03 em further than that projection. Exact lines put the axis 0.8 of the line from the head (12, 18, 24 and 36pt). In tbLrV the auto 1.5/2 lines put their axis 7.0 and 7.1pt (half a 14.1pt single line) from the left edge of the strip and the atLeast 24pt line 16.9pt from it, while the exact lines kept the axis 0.2 of the line from the left edge, as the reflected tbRl strip. Library scope: the exact text-line override uses WORD_EXACT_LINE_BASELINE in mode 15, the measured mode. The earlier-mode counterexample had 25pt exact strips on an 18pt line grid, with Word placing the unwrapped body columns at the strip centre. Outside mode 15 exact text lines use the ordinary line-box projection. On a lines grid a vertical line without East Asian characters takes whole cells from its design single line in either code-page class (the 14pt MS Mincho and Noto Sans Latin lines took two 18pt cells, Times New Roman one). A w:position (§17.3.2.24) moves the whole centred box of its run across the line, so a raised run lengthens the line toward the head and a lowered one toward the tail, while a line whose every run shares one position keeps its glyphs on the unmoved axis and grows only by the part of a raise beyond its tail half; an automatic multiple multiplies the single line, not the added extent. The mark line of an empty paragraph is the vertical single line of its ascii face (WORD_EMPTY_MARK_ASCII_FACE). Quarter-turned frames take the same single line: a DrawingML text box with bodyPr vert, vert270, eaVert or mongolianVert and a table cell with textDirection tbRl, btLr or tbRlV. In the frames that turn every glyph (vert, vert270, tbRl and btLr cells) the line keeps its horizontal partition with the addition split equally; in the frames that keep East Asian glyphs upright (eaVert, mongolianVert, tbRlV cells) the line takes the centred box of a vertical section, its upright glyphs and ruby guides on the axis and turned text half the (ascent - descent) of its font box tailward, and mongolianVert strips run in reverse order with each strip keeping that arrangement. vert2 evidence (Windows Word 16.0.20625, 49 synthetic controls): w:position of 3, 6, 12, -3 and -6pt on an East Asian run, a Latin run and the whole line at 9, 10.5 and 14pt for MS Mincho, Times New Roman/MS Mincho, Arial/Meiryo and Noto Sans text in tbRl and tbLrV, with exact 24, atLeast 24 and auto 1.5 lines: every glyph within 1.2pt of the PDF (mostly 0.35pt); empty paragraphs with 8-20pt marks, under exact, atLeast and auto 1.5 and on an 18pt grid: within 0.3pt; text boxes and cells of every listed direction with three sizes, a ruby line, a raised run and an exact line: within 0.5pt, except btLr cells, whose 0.55pt offset is the rule inset of WORD_ROTATED_CELL_RULE_INSET. Outside this evidence: the extra space of automatic multiples and atLeast minima inside mongolianVert strips. A numbering label is painted as the text of its line is: its East Asian characters (ideographs, enclosed and fullwidth digits, black circles) stand upright, one cell each and centred on the axis, with the vertical forms of brackets, commas and full stops, and its other characters are turned with their own face\'s (ascent - descent) / 2 tailward of the axis. Windows Word 16.0.20625 controls (2026-12-24, 99 pages of three items; ideographic, parenthesised, decimal, circled, fullwidth and bullet labels in MS Mincho and Times New Roman of the text\'s size and 16pt; tab and space suffixes; tbRl and tbLrV; with and without an 18pt grid) put every upright label character within 0.06pt of the axis and turned ones 0.33 (Times New Roman) and 0.36 em (MS Mincho) from it, from the start of the label on. Glyphs of a symbol font are turned with the line, in a label and in the text alike, although UAX #50 stands their private-use codes and most of the characters they convert to upright: Wingdings F0D8, F0FC, F0A7, F06C and F076 and Symbol F0B7 and F0AE (15 pages, tbRl and tbLrV, as a level text, as run characters and as w:sym), while a black circle typed in MS Mincho stands upright beside them. Upright frames and cells take the same cells as their text does, not measured for labels. The space of an atLeast minimum lies before half the single line, a Far East face\'s leading included: Windows Word 16.0.20625 controls (2026-12-24, 26 pages, mode 15, no grid, MS Mincho 10.5pt, atLeast 18, 24 and 30pt) keep the axis 7.1pt from the tail of a tbRl line with no label and with MS Mincho and Times New Roman labels of 10.5, 16 and 20pt.',
});

/** One thirtieth of an em: the vertical single-line addition measured by
 * WORD_VERTICAL_LINE_CENTRED_BOX across 9-14pt Latin and Far East faces. */
export const WORD_VERTICAL_SINGLE_LINE_EXTRA_EM = 1 / 30;

/** WORD_VERTICAL_LINE_CENTRED_BOX: the run's addition to its single line in
 * an upright vertical section, scaled by the Far East multiplier when the
 * face is of that code-page class. */
export function wordVerticalSingleLineExtraPx(emPx: number, farEast: boolean): number {
  return emPx * WORD_VERTICAL_SINGLE_LINE_EXTRA_EM
    * (farEast ? WORD_FAR_EAST_SINGLE_LINE_FACTOR : 1);
}

/** Twentieths of a point per point: Word's layout unit (twips). */
const TWIPS_PER_POINT = 20;

/** WORD_VERTICAL_LINE_CENTRED_BOX: a run's vertical single line — its
 * horizontal single line plus the addition — in whole twips. `scale` is the
 * caller's px-per-point. */
export function wordVerticalSingleLinePx(
  horizontalSinglePx: number,
  emPx: number,
  farEast: boolean,
  scale = 1,
): number {
  const singlePt = (horizontalSinglePx + wordVerticalSingleLineExtraPx(emPx, farEast)) / scale;
  return Math.round(singlePt * TWIPS_PER_POINT) / TWIPS_PER_POINT * scale;
}

/** WORD_RUBY_ALIGN_PLACEMENT: in a horizontal line every letter of a base
 * under a rightVertical guide, the last one included, advances this fraction
 * of an em less than its pitch, whatever face paints it. The em is the
 * size of the run that holds the w:ruby, one for the whole base; it is not
 * the base letters' size. */
export const WORD_RUBY_RIGHT_VERTICAL_BASE_NARROWING_EM = 0.1;

/** ECMA-376 §17.3.3.1 (rubyAlign) and §17.18.75 (ST_RubyAlign) name the
 * guide alignments with prose examples only; the run's own advance when the
 * guide is longer than its base is not specified. */
export const WORD_RUBY_ALIGN_PLACEMENT = defineCompatibilityRule({
  id: 'word-ruby-align-placement',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'ruby-align-placement',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'A ruby run advances by the larger of its base and guide text. When the guide is shorter, the slack S along the base is placed by w:rubyAlign: center keeps S/2 before the guide, left none, right all of it, distributeLetter puts the first and last guide letters at the base edges with S/(n-1) between letters (a single letter centres), and distributeSpace gives each of the n letters S/n, half of it at either end. When the guide is longer the guide starts at the run start with its natural spacing and the base sits inside the widened run: at its start for left, at its end for right and centred otherwise, the neighbouring text following the widened run. Evidence: Windows Word 16.0.20625 PDF exports (vert1 set) of MS Mincho 10.5pt base text with 5pt MS Mincho guides, each value over a three-letter base with a two-letter guide and over a one-letter base with a five-letter guide, in lrTb, tbRl and tbLrV sections: every guide and base letter lay within 0.15pt of these positions along the line in all three directions. rightVertical in a tbRl or tbLrV section aligns like center along the line (its across-line offset is WORD_VERTICAL_RUBY_UPRIGHT_GUIDE). In a horizontal line Word sets a rightVertical guide as a vertical column to the right of a narrowed base (ECMA-376 §17.18.75 requires the vertical guide to the right of the base), centred across the line on the base\'s font box (WORD_RUBY_RIGHT_VERTICAL_BASE_NARROWING_EM, ruby-cell.ts). Windows Word 16.0.20625 control exports of that layout (MS Mincho, Meiryo and Yu Mincho bases of 10.5 and 14pt, 1-4 letters, guides of 1-6 letters at 3.5, 5, 7 and 10pt, hpsRaise 0, 9 and 18pt, lines of automatic height): every base letter, the last included, advances 0.1 em less than its natural advance (1.05pt at 10.5pt, 1.40pt at 14pt, the same in all three faces, for Latin letters, and for every guide size, length and raise); the guide letters stack one guide size apart, the column is centred across the line on the base\'s font box and hpsRaise does not move it; the cell then advances by the narrowed letters and the guide\'s own vertical single line (WORD_VERTICAL_LINE_CENTRED_BOX), and the column stands in the middle of that line. Over 896 cells (guides of eight faces at 4-20pt over 1-4 letter bases of 10.5, 14, 18 and 20pt) this holds within 0.12pt, one unit of the export, while a last letter that kept its pitch would miss every cell by 1-2.1pt. The narrowing does not depend on the painting face: Meiryo, Yu Mincho, MS Mincho and, for Latin letters, Times New Roman share 0.1 em although their vertical boxes run from 1.0 to 1.5 em. A Noto Sans JP base, which the Windows export paints through MS PGothic at natural glyph positions, has the same narrowed cell, so its unnarrowed glyph pitch is a property of that export and not of the layout. Windows Word 16.0.20625 exports of exact line spacing (exactfit: 18pt base, four 9pt guide letters on exact 36pt; exactoverflow: 10.5pt base, 7pt guides of 2, 3, 6 and 8 letters on exact 18pt) put the column centred on the base font box whatever the line height: Word neither shrinks, shifts nor clips a column taller than an exact line, and it reaches into the adjacent lines. Neither exact line spacing nor an en-GB default language moves the narrowing. The public docx-022 (18pt bases with 9pt guides in a document of 9pt default text, whose w:r holding the w:ruby sets no size) narrows by 0.9pt per letter on both Mac and Windows, because the em is the resolved size of that holding run. Windows Word 16.0.20625 exports of 82 rubies set that size apart, one at a time, from the base\'s (10.5, 20 and 36pt), the paragraph mark\'s, the paragraph style\'s, the document default\'s (9 and 14pt), the neighbours\', hpsBaseText and the guide\'s: the narrowing is 0.1 em of the holding run\'s own size (5-54pt), else of its character style\'s, its paragraph style\'s or the document default\'s, in every one, in MS Mincho, Meiryo, Yu Gothic, MS PGothic and a face no host has. A base of 20, 12 and 20pt letters narrows by one amount, and 2pt of w:spacing on the base run changes nothing: the narrowing replaces it. 2pt of w:spacing on the holding run is added once, after the column; the library does not add it. Library policy: the narrowing is WORD_RUBY_RIGHT_VERTICAL_BASE_NARROWING_EM of the holding run\'s size, in place of the base\'s own character spacing (a model without that size takes each letter\'s own); the guide is planned as a vertical run of its own size (WORD_VERTICAL_RUBY_UPRIGHT_GUIDE: kana and ideographs upright, Latin turned) and stacked from the column start; the column is as wide as the guide\'s own vertical single line (WORD_VERTICAL_LINE_CENTRED_BOX, from the guide faces\' own data), and the cell advances by the narrowed base and that width; no face-specific value is used. hpsRaise does not move the column. A tall column extends its line above and below the base\'s font box as far as it reaches, at the base\'s w:position and vertAlign displacement or none; the column does not widen the base to a longer guide and takes no snapToChars cell rounding; fitText and snapToChars replace the spacing the narrowing is applied through. Library scope: lines of a horizontal section in no quarter-turned frame, under no character-allocation grid (snapToChars, linesAndChars) and over a base, every one of its w:rubyBase runs included, of left-to-right text with no complex-script run, right-to-left control or cursively joining letter (a vertical section, a btLr section, a rotated cell or text box, a grid, or any other base keeps the guide above, unmeasured). Library scope: the widening applies to a run with an authored w:rubyAlign, the only class the controls measured (every control authored the value); a run without one keeps the previous placement, centred and overhanging its neighbours. Library scope, outside this evidence: the cell is one geometry for measurement, wrapping, grids, fitText and paint. A base split into pieces (by its w:rubyBase runs, script slot or case) is one cell that is admitted (fitText pieces included), retracted ahead of a line-start-forbidden follower (with any line-end-forbidden opener before it, and restoring the line\'s extents) and wraps whole; a forbidden cell leader that cannot pull anything down stays past the line end, as for ordinary text, and an opener moves to the next line with the cell after it when both fit there: its first piece takes the base offset and its last piece the rest (vert4: 東A, AB東 and 東京 bases reaching the line end after 40-46 and 63-69 ideographs in lrTb and tbRl, under 9-letter centred and left guides and a 1-letter centred guide, broke at the same places as one indivisible cell in all 126 paragraphs). A fitText base is fitted to its width first (ECMA-376 section 17.3.2.14 fits the run\'s own contents) and the cell widens from there; under snapToChars the widened cell takes whole character cells. Letters are spaced one grapheme at a time; a turned guide cell is split into its letters only when a distributed alignment spaces them, at their contextual offsets in the turned cell, and a run of a cursively joining script stays one unit. On a snapToChars grid a Latin base is compared with its guide by its own glyphs, the box its guide is aligned on: a guide no longer than them leaves the base in its script block and aligns on the glyphs as placed there, a longer guide widens it to whole cells of its own; an East Asian base is compared and aligned by its whole cells. Each w:rt run is shaped in its own faces; adjacent runs whose characters select the same face are shaped as one text, and a turned guide unit in an upright frame is offset by its own face\'s box. On a snapToChars grid an unwidened cell is admitted by the script-block allocation its pieces take where they are placed. A guide longer than a base of several letters (whether Word then spreads the base letters) is outside this evidence; the base stays one block.',
});

/** ECMA-376 §17.3.2.20 gives each run its own w:lang; §17.3.3.24 lets a guide
 * (w:rt) hold several runs. */
export const WORD_RUBY_GUIDE_LANGUAGE = defineCompatibilityRule({
  id: 'word-ruby-guide-language',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'docx-193-ruby-language',
    application: 'Microsoft Word',
    version: 'build not recorded in the PDF exports',
    platform: 'Windows',
  },
  description: 'A phonetic guide is drawn whole in the language of its first run with text: a later run\'s w:lang, the base run\'s w:lang and w:rubyPr/w:lid do not change its glyphs. Measured in compatibility mode 15 on horizontal right-to-left guides (w:bidi ur-PK and ar-SA); the other language axes, modes and directions follow the same rule by inference.',
});

/** WORD_RUBY_GUIDE_LANGUAGE: the w:rt run whose languages the guide takes. */
export function wordRubyGuideLanguageRun<Run extends Readonly<{ text: string }>>(
  runs: readonly Run[],
): Run | undefined {
  return runs.find((run) => run.text !== '');
}

/** WORD_RUBY_ALIGN_PLACEMENT: where the base sits inside a run widened by
 * `overhang` to a longer guide. */
export function wordRubyBaseOffset(align: string | undefined, overhang: number): number {
  if (!(overhang > 0)) return 0;
  if (align === 'left') return 0;
  if (align === 'right') return overhang;
  return overhang / 2;
}

/** WORD_RUBY_ALIGN_PLACEMENT: the lead before the first of `count` guide
 * letters and the gap added after each letter when the guide is `slack`
 * shorter than its base. */
export function wordRubyGuideSpacing(
  align: string | undefined,
  slack: number,
  count: number,
): Readonly<{ leadPt: number; gapPt: number }> {
  if (align === 'left' || count <= 0 || slack === 0) return { leadPt: 0, gapPt: 0 };
  // A guide longer than a base that was not widened to it (a base split into
  // pieces) overhangs by the same alignment, without letter spacing.
  if (slack < 0) return { leadPt: align === 'right' ? slack : slack / 2, gapPt: 0 };
  if (align === 'right') return { leadPt: slack, gapPt: 0 };
  if (align === 'distributeLetter') {
    return count > 1 ? { leadPt: 0, gapPt: slack / (count - 1) } : { leadPt: slack / 2, gapPt: 0 };
  }
  if (align === 'distributeSpace') return { leadPt: slack / (2 * count), gapPt: slack / count };
  return { leadPt: slack / 2, gapPt: 0 };
}

/** ECMA-376 §17.3.3.25 places the guide above the base; Part 4 §14.11.7 and
 * §17.18.93 turn the line in vertical sections but do not say how the guide's
 * glyphs face. */
export const WORD_VERTICAL_RUBY_UPRIGHT_GUIDE = defineCompatibilityRule({
  id: 'word-vertical-ruby-upright-guide',
  evidence: {
    kind: 'office-observation',
    syntheticFixtureId: 'vertical-ruby-upright-guide',
    application: 'Microsoft Word',
    version: '16.0.20625',
    platform: 'Windows',
  },
  description: 'In a tbRl or tbLrV section a ruby guide is a vertical run of its own size: its glyphs take the orientation the base text would give them (kana, ideographs, the long vowel mark, small kana, full-width brackets and full-width Latin upright; Latin letters and digits turned, their baseline (ascent - descent) / 2 tailward of the guide axis), and the guide axis lies hpsRaise from the base axis toward the line head (rightVertical: hpsRaise minus half the guide size). The guide reserves half of its own vertical single line beyond its axis, so a ruby line extends max(base half line, hpsRaise + half the guide single line) toward its head (WORD_VERTICAL_LINE_CENTRED_BOX). Evidence: Windows Word 16.0.20625 PDF exports (vert1 set) of MS Mincho and Century/Yu Mincho 10.5pt base text in tbRl and tbLrV sections with guides of 3.5, 5, 7 and 10.5pt at hpsRaise 9pt and 5pt guides at 5 and 15pt: guide centres lay 8.82-9.03pt (Yu Mincho 8.70-8.88pt), 4.92 and 15.00pt from the base glyph centres; 5pt rightVertical guides 6.48-6.50pt (Yu Mincho 6.36pt); the Tokyo and 2026 guides were turned with their baselines 1.77pt from the guide axis; line pitches of the 5, 7 and 10.5pt guide lines and of the 5 and 15pt raises lay within 0.12pt of the reserve above. Library policy outside this evidence: a guide with several font slots plans each span in the face its slot selects, the guide single line is the tallest of the guide\'s own faces (each face\'s admitted Office single line, a Far East face\'s 1.3 included, else its measured box with the addition of the class of the text it paints), and the guide is planned and painted without kerning.',
});
