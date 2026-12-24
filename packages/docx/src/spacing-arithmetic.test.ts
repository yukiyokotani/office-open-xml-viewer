import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { textAdvanceWidth } from './line-breaker/advance.js';
import { recordSpacingFixture, spacingFixtures } from './test-support/spacing-arithmetic.test-support.js';
const mainStreams = JSON.parse(readFileSync(
  new URL('./spacing-arithmetic-main.json', import.meta.url), 'utf8',
)) as Record<string, unknown>;

// Follow word-space-fit-parity.test.ts's captured main-oracle data pattern.
// Captured with this recording canvas at 4bcb91c487e38393aadb3f3b70a732adf2c7b708;
// these are previous-renderer results, never Office fidelity references.
// The fixture now declares Arial present (absent faces size lines from their
// painting fallback), so only the recorded font strings gained the local
// route's resolved family; every geometry value is unchanged. The font
// strings were edited again when the generic moved ahead of the script
// fallbacks (font-routes.ts tailList); geometry is unchanged.
// 'review-justified' was re-recorded when WORD_LINE_END_SPACE_HANGS took the
// line-end space out of justification slack: only its gap offsets changed.
// 'kashida' (highKashida) was re-recorded for WORD_KASHIDA_LINE_FIT: its
// over-wide Latin run now force-breaks at 0.8 of the width; every advance,
// transform and fill keeps its arithmetic. Its two elongated words were
// re-recorded for WORD_CURSIVE_LETTER_TRACKING: this canvas does not space
// joined letters and counts a join control as a letter, so each is drawn whole
// and untracked, ending at the right edge of its unchanged advance.
// WORD_RUN_DIRECTION_ISOLATE put the space that ends its Arabic line at the end
// of the left-to-right line, so the two words start at the left edge; as it
// hangs there, the first word takes one more elongation.
// 'vertical' and 'vertical-upright' were re-recorded for
// WORD_VERTICAL_LINE_CENTRED_BOX: only the cross-line translate of each glyph
// moved to the centred line axis; advances and fills are unchanged.
// 'vertical-upright' was re-recorded when CJK fallbacks moved ahead of the
// generic only for East Asian slot text: its Latin fills gained the Latin
// route's font string; every advance, transform and position is unchanged.
// Only the sans font strings gained the system-ui symbol fallback.
// All numeric fields are unrounded doubles, including retained cluster advances
// and offsets, every transform argument, and every fill's complete paint state.
describe('unexcluded text keeps main spacing arithmetic bit for bit', () => {
  it.each(spacingFixtures)('$id paint stream and advances', async fixture => {
    expect(await recordSpacingFixture(fixture)).toEqual(mainStreams[fixture.id]);
  });

  it('adds grid and tracking to the scaled natural width in main order', () => {
    for (const text of ['AV To WAVE AVATAR', '甲乙😀', 'سلام']) {
      const n = [...text].length;
      const pitches = text === 'سلام' ? n - 1 : n; // One for the lam-alef.
      for (const [natural, grid, scale, tracking] of [
        [143.125, 1200 / 4096, 0.66, 0.35],
        [77.33333333333333, -0.1, 1.33, -0.15],
        [175.7744903564453, 0.1, 0.66, 0.35],
      ]) {
        expect(textAdvanceWidth(natural, text, grid, scale, tracking)).toBe(
          natural * scale + n * grid + pitches * tracking,
        );
      }
    }
  });
});
