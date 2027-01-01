import { describe, expect, it } from 'vitest';
import { FONTS, retainStubParagraph, type StubParagraph, type StubRun } from './test-support/word-space-fit.test-support.js';

// WORD_JUSTIFIED_STRETCH_ORDER. BIZ UDGothic Bold: a space is half an em, the
// average character width 0.839 em.
const run = (text: string, sizePt = 20): StubRun =>
  ({ text, sizePt, ascii: 'BIZ UDGothic', eastAsia: 'BIZ UDGothic', bold: true });
const SPACE = 10;
const AVERAGE = 20 * 1718 / 2048;
// The fixture holds no Hangul: a syllable is one em wide.
Object.assign(FONTS['BIZ UDGothic|700']!.advances, { '\ud55c': 2048 });
Object.assign(FONTS['BIZ UDGothic|700']!.ink, { '\ud55c': [0, 2048] });

type Options = Partial<Pick<StubParagraph, 'justification' | 'environment'>> & { readonly after?: string };

/** The characters of the first line with their left edges. */
function firstLine(runs: readonly StubRun[], bandPt: number, justification: StubParagraph['justification'],
  environment: StubParagraph['environment']) {
  return retainStubParagraph({ runs, bandPt, justification, environment }).lines[0]!.placements
    .flatMap((placement) => placement.kind === 'text'
      ? placement.clusters.map((cluster, index) => ({ character: [...placement.text][index]!, xPt: placement.origin.xPt + cluster.offset.xPt }))
      : [])
    .sort((left, right) => left.xPt - right.xPt);
}

/** What justification adds after every character but the last of the line
 * `runs`, given `slackPt` more room than it needs, before a word that wraps. */
function added(runs: readonly StubRun[], slackPt: number, options: Options = {}): number[] {
  const environment = { compatibilityMode: 15, __eastAsianDefaultFont: true, ...options.environment };
  const text = runs.map((each) => each.text).join('').replaceAll('\t', '');
  const count = text.length;
  const natural = firstLine([...runs, run(' A')], 5000, 'left', environment).slice(0, count + 1);
  const after = options.after ?? ' AAAAAAAAAAAAAAAAAAAA';
  const line = firstLine(after ? [...runs, run(after)] : runs, natural[count]!.xPt + slackPt, options.justification ?? 'both', environment)
    .slice(0, count);
  expect(line.map(({ character }) => character).join('')).toBe(text);
  return line.slice(1).map(({ xPt }, index) => (xPt - natural[index + 1]!.xPt) - (line[index]!.xPt - natural[index]!.xPt));
}
const near = (values: readonly number[]) => values.map((value) => expect.closeTo(value, 6));

describe('WORD_JUSTIFIED_STRETCH_ORDER', () => {
  const limits = [['one and a half times its advance in mode 15', 15, SPACE / 2],
    ['the average character width in mode 14', 14, AVERAGE - SPACE],
    ['the average character width without a mode', undefined, AVERAGE - SPACE]] as const;

  it.each(limits)('widens a space alone up to %s, then every gap alike', (_name, compatibilityMode, roomPt) => {
    const environment = { compatibilityMode };
    expect(added([run('一丙 乙甲')], roomPt - 1, { environment })).toEqual(near([0, 0, roomPt - 1, 0]));
    // 一丙, 丙 before the space, the space itself, 乙甲.
    expect(added([run('一丙 乙甲')], roomPt + 8, { environment })).toEqual(near([2, 2, roomPt + 2, 2]));
    expect(added([run('AB CD')], roomPt + 8, { environment })).toEqual(near([0, 0, roomPt + 8, 0]));
  });

  it('counts the scale of the characters and half of the pitch added to them in modes below 15', () => {
    const environment = { compatibilityMode: 14 };
    const line = (format: Partial<StubRun>, slackPt: number) => added([{ ...run('一丙 乙甲'), ...format }], slackPt, { environment });
    const scaledPt = (AVERAGE - SPACE) / 2;
    expect(line({ charScale: 0.5 }, scaledPt + 8)).toEqual(near([2, 2, scaledPt + 2, 2]));
    // A pitch of 2pt widens the space to 12pt, and the limit by 1pt.
    const pitchedPt = AVERAGE + 1 - (SPACE + 2);
    expect(line({ charSpacing: 2 }, pitchedPt + 8)).toEqual(near([2, 2, pitchedPt + 2, 2]));
  });

  it('shares out the smallest slack', () => {
    expect(added([run('一丙 乙甲')], 0.25)).toEqual(near([0, 0, 0.25, 0]));
  });

  it('fills spaces of two sizes in proportion in mode 15 and to the same room before it', () => {
    const runs = [run('AB'), run(' ', 40), run('CD'), run(' '), run('AB')];
    expect(added(runs, 6)).toEqual(near([0, 0, 4, 0, 0, 2, 0]));
    // Rooms of 2 and 1 times AVERAGE - SPACE: the larger gives way first.
    const roomPt = AVERAGE - SPACE;
    expect(added(runs, 6, { environment: { compatibilityMode: 14 } })).toEqual(near([0, 0, 6, 0, 0, 0, 0]));
    expect(added(runs, 2 * roomPt, { environment: { compatibilityMode: 14 } }))
      .toEqual(near([0, 0, 1.5 * roomPt, 0, 0, roomPt / 2, 0]));
  });

  it('gives every space the same before mode 15 without an East Asian default font', () => {
    const environment = { compatibilityMode: 14, __eastAsianDefaultFont: false };
    expect(added([run('AB'), run(' ', 40), run('CD'), run(' '), run('AB')], 6, { environment }))
      .toEqual(near([0, 0, 3, 0, 0, 3, 0]));
    expect(added([run('一丙 乙甲')], 8, { environment })).toEqual(near([2, 2, 2, 2]));
    // The gap grows to 10pt; then the space, both gaps and the ideographs take a part each.
    expect(added([run('一丙AB CD')], 4, { environment })).toEqual(near([0, 4, 0, 0, 0, 0]));
    expect(added([run('一丙AB CD')], 11, { environment })).toEqual(near([2, 7, 0, 0, 2, 0]));
  });

  it.each([15, 14])('leaves the letters of a distribute line alone in mode %i without an East Asian default font', (compatibilityMode) => {
    const environment = { compatibilityMode, __eastAsianDefaultFont: false };
    expect(added([run('AB CD')], 13, { justification: 'distribute', environment })).toEqual(near([0, 0, 13, 0]));
  });

  it('keeps the equal spread of a final distribute line before mode 15 without an East Asian default font', () => {
    const environment = { compatibilityMode: 14, __eastAsianDefaultFont: false };
    expect(added([run('一丙AB CD')], 12, { justification: 'distribute', environment, after: '' }))
      .toEqual(near([2, 2, 2, 2, 2, 2]));
  });

  it('gives a space between ideographs one part, and U+3000 between words none, in mode 15 without an East Asian default font', () => {
    const environment = { __eastAsianDefaultFont: false };
    for (const justification of ['both', 'distribute'] as const) {
      const line = (text: string, slackPt: number) => added([run(text)], slackPt, { justification, environment });
      // The space of 10pt grows to 15pt, and is one opening of three.
      expect(line('一丙 乙甲', 11)).toEqual(near([2, 0, 7, 2]));
      expect(line('AB\u3000CD AB', 13)).toEqual(near([0, 0, 0, 0, 0, 13, 0]));
      expect(line('一\u3000CD AB', 9)).toEqual(near([0, 2, 0, 0, 7, 0]));
    }
  });

  it('widens automatic gaps after the spaces and before the ideographs', () => {
    // A quarter em, 5pt, which grows to half an em.
    const environment = {};
    const runs = [run('一丙AB CD')];
    expect(added(runs, 5, { environment })).toEqual(near([0, 0, 0, 0, 5, 0]));
    expect(added(runs, 8, { environment })).toEqual(near([0, 3, 0, 0, 5, 0]));
    expect(added(runs, 16, { environment })).toEqual(near([2, 7, 0, 0, 7, 0]));
  });

  it('widens the automatic gaps after the last tab only', () => {
    expect(added([run('一A\t一A')], 4)).toEqual(near([0, 0, 4]));
  });

  it('widens the automatic gaps beside Hangul, where no other opening is', () => {
    for (const eastAsiaLanguage of ['ja-JP', 'ko-KR']) {
      const environment = { eastAsiaLanguage };
      expect(added([run('\ud55c\ud55cAB')], 4, { environment })).toEqual(near([0, 4, 0]));
      expect(added([run('\ud55c\ud55cAB CD')], 8, { environment })).toEqual(near([0, 3, 0, 0, 5, 0]));
      expect(added([run('\ud55c\ud55cAB CD')], 16, { environment })).toEqual(near([0, 8, 0, 0, 8, 0]));
    }
    // In a document in Korean the ideographs open nothing either.
    expect(added([run('一丙AB')], 7, { environment: { eastAsiaLanguage: 'ko-KR' } })).toEqual(near([0, 7, 0]));
  });

  it('widens automatic gaps under the kashida types and thaiDistribute from mode 15 on', () => {
    const line = (justification: Options['justification'], compatibilityMode: number, slackPt: number) =>
      added([run('一丙AB CD')], slackPt, { justification, environment: { compatibilityMode } });
    // Under the kashida types the gap has no width of its own to grow to first.
    expect(line('lowKashida', 15, 8)).toEqual(near([0, 1.5, 0, 0, 6.5, 0]));
    expect(line('thaiDistribute', 15, 8)).toEqual(near([0, 3, 0, 0, 5, 0]));
    expect(line('thaiDistribute', 15, 16)).toEqual(near([0, 8, 0, 0, 8, 0]));
    // A thaiDistribute line without such a gap keeps equal parts.
    expect(added([run('AB'), run(' ', 40), run('CD'), run(' '), run('AB')], 6, { justification: 'thaiDistribute' }))
      .toEqual(near([0, 0, 3, 0, 0, 3, 0]));
    for (const justification of ['lowKashida', 'thaiDistribute'] as const) {
      expect(line(justification, 14, 8)).toEqual(near([0, 0, 0, 0, 8, 0]));
    }
  });

  it.each([15, 14])('gives the letters of a distribute line their part in mode %i', (compatibilityMode) => {
    const environment = { compatibilityMode };
    const roomPt = compatibilityMode === 15 ? SPACE / 2 : AVERAGE - SPACE;
    for (const after of [' AAAAAAAAAAAAAAAAAAAA', '']) {
      const options: Options = { justification: 'distribute', environment, after };
      expect(added([run('AB CD')], roomPt - 1, options)).toEqual(near([0, 0, roomPt - 1, 0]));
      expect(added([run('AB CD')], roomPt + 8, options)).toEqual(near([2, 2, roomPt + 2, 2]));
    }
  });

  it('leaves the list label of a distribute line as it is', () => {
    const label: StubRun = { ...run('AB '), listLabel: true };
    expect(added([label, run('AB CD')], 13, { justification: 'distribute' })).toEqual(near([0, 0, 0, 2, 2, 7, 2]));
  });

  it('opens the boundary between two runs where the line may not break, and both sides of U+3000', () => {
    expect(added([run('一'), run('、丙')], 6)).toEqual(near([3, 3]));
    expect(added([run('AB\u3000CD AB')], SPACE / 2 + 6)).toEqual(near([0, 2, 2, 0, 0, SPACE / 2 + 2, 0]));
  });

  it('keeps its limits out of the painted line', () => {
    // A line with a field that body pagination does not know as plain text
    // paint is not given the grid space below it at the end of a page.
    const fields = (compatibilityMode: number) => retainStubParagraph(
      { runs: [run('AB CD')], bandPt: 500, justification: 'both', environment: { compatibilityMode } },
    ).lines[0]!.placements.map((placement) => Object.keys(placement).sort());
    expect(fields(14)).toEqual(fields(15));
  });

  it('widens the spaces only in a document in Korean', () => {
    const environment = { eastAsiaLanguage: 'ko-KR' };
    expect(added([run('一丙 乙、甲')], 30, { environment })).toEqual(near([0, 0, 30, 0, 0]));
    expect(added([run('AB\u3000CD AB')], 30, { environment })).toEqual(near([0, 0, 0, 0, 0, 30, 0]));
  });
});
