import { defineCompatibilityRule } from './compatibility.js';

export const WORD_RUN_DIRECTION_ISOLATE = defineCompatibilityRule({
  id: 'word-run-direction-isolate',
  evidence: {
    kind: 'office-observation', syntheticFixtureId: 'bidi-run-direction-isolate',
    application: 'Microsoft Word', version: '16.0.20527', platform: 'Windows',
  },
  description: 'ECMA-376 §17.3.1.6 and §17.3.2.30 distinguish paragraph direction and run direction. Observed Word ordering, not a prescribed OOXML bidi algorithm: the text of consecutive runs of one direction (w:rtl, or none; w:cs is none) is one UAX #9 directional isolate of that direction, in paragraphs of both directions and also when the direction is that of the paragraph. A formatting seam does not end it; a tab, a line break and the result of a PAGE or NUMPAGES field do, and such a result stands for itself, so that "2/5" of two fields follows the paragraph. A w:sym character is text without w:rtl whatever its run says: it joins such neighbours and other symbols from left to right, parts the w:rtl text around it and is no letter to the digits after it (18-25 [box] 26-35 keeps the ages at their boxes), while the same code in w:t is text of its run. Inside, spaces, punctuation and symbols keep their UAX #9 classes: Word overrides none, only the numbers of WORD_RTL_DIGITS. Windows controls, modes 14 and 15, both paragraph directions, cover Arabic, Persian, Hebrew, Latin, digits, signs, dates and the spaces between them, in one run and across formatting seams; earlier ones modes unset/11/12, medium/high kashida and logical start/end alignments. Every line resolves by itself, as Word resolves it: after a wrap no earlier letter counts. The spaces that end a line stay in the isolate of their run, at a soft line end as before the paragraph mark: a Latin word and its space that end a right-to-left line keep the space on the right, between them and the Arabic text, and Arabic text after a left-to-right label keeps it on the left, between the label and itself (blk-0898-kfit6 LA rows). Before mode 15 the space after right-to-left text at a soft line end stays with that text in a run without w:rtl too (blk-0898-bidi-order label rows, modes none and 15). Only where that text reaches the outer edge of the line do the spaces of a soft line end hang outside (blk-0898-bidi-fit, bidi-fitctl, w2041-final; UAX #9 L1); on a left-to-right line without room for a space between its label and its Arabic text, that space is narrowed as on right-to-left lines (WORD_RTL_LINE_END_SPACE_HANGS), a library policy no control measured. Library scope: compatibility shape text without authoritative run-direction provenance isolates only its w:rtl runs, and a fixed cell (ruby, fitText, tate-chu-yoko) whose text changes level inside keeps one segment, placed by its first right-to-left character (#2076, #2090). Not reproduced: in a paragraph of several lines Word places a sign beside an Arabic number (10%, a parenthesis) on the other side of the space next to it. This rule changes ordering only, not line fitting or source-space budgets.',
});

export function wordRunDirectionSpan(segment: unknown): 'ltr' | 'rtl' | 'own' | undefined {
  const { text, rtl, runIsolate } = segment as { text?: unknown; rtl?: unknown; runIsolate?: 'own' | 'ltr' };
  if (typeof text !== 'string') return undefined;
  return runIsolate ?? (rtl === true ? 'rtl' : 'ltr');
}

export const WORD_NEUTRAL_SCRIPT_ATTACHMENT = defineCompatibilityRule({
  id: 'word-neutral-script-attachment',
  evidence: {
    kind: 'library-policy',
    reference: 'packages/docx/src/layout/compatibility.test.ts#keeps neutral characters attached to the active script slice',
  },
  description: 'Weak and neutral non-letter characters stay with the active complex-script slice instead of opening additional formatting segments. Library policy, no Office measurement: neutral characters stay in the active script slice (PR #368); [MS-OI29500] §2.1.88 does not state it.',
});

export const WORD_KASHIDA_FINAL_FORM_PRIORITY = defineCompatibilityRule({
  id: 'word-kashida-final-form-priority',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/kashida-priority.test.ts#uses the BaRa join (Beh->Yeh) over the final-letter join in بين',
  },
  description: 'Apply the measured kashida final-letter priority classes only at a word-final following letter instead of copying the broader Qt final-form conditions. Evidence (observed Office behaviour): issue #954, with adjudication in PR #943 and PR #970.',
});

export const WORD_VERTICAL_TU_CORNER_PLACEMENT = defineCompatibilityRule({
  id: 'word-vertical-tu-corner-placement',
  evidence: {
    kind: 'regression-test',
    reference: 'packages/docx/src/vertical-text.test.ts#does NOT ink-centre a substituted Tu comma even when ink metrics are present',
  },
  description: 'Keep a substituted vertical Tu comma or full stop at the font-designed upper-right cell position rather than ink-centering it geometrically. Evidence (observed Office behaviour): Word PDF of a corpus document in PR #793; follows the UAX #50 Tu class and JIS X 4051 corner placement.',
});

export function wordNeutralAttachesToActiveScript(character: string): boolean {
  return !/\p{L}/u.test(character);
}

export function wordKashidaFinalFormApplies(
  beforeCodePointIndex: number,
  lastLetterCodePointIndex: number,
): boolean {
  return beforeCodePointIndex === lastLetterCodePointIndex;
}

export function wordPreservesVerticalTuCorner(
  substitutedPunctuationCodePoint: number | null,
): boolean {
  return substitutedPunctuationCodePoint !== null;
}
