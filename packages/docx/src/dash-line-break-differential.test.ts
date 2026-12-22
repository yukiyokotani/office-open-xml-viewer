import { beforeAll, expect, it } from 'vitest';
import {
  initParser, lineText, paragraphLayouts, parse, runs, type Options,
} from './test-support/one-paragraph-layout.test-support.js';

// WORD_DASH_LINE_BREAKS over seeded texts of letters, digits, dashes and
// spaces, compared with the rule written down on its own: a line ends after
// spaces or after a dash and nowhere else, and is filled greedily.

beforeAll(initParser);

function random(seed: number): () => number {
  let state = seed;
  return () => (state = (Math.imul(state, 1664525) + 1013904223) >>> 0) / 2 ** 32;
}

/** The lines of `text` in a band of `band` characters; undefined where a
 * piece between two breaks is wider than the band. */
function greedy(text: string, band: number): string[] | undefined {
  const lines = [''];
  for (const piece of text.match(/[^ \-\u2013\u2014]*(?:[-\u2013\u2014]| +|$)/gu)!) {
    const ink = piece.trimEnd().length;
    if (ink > band) return undefined;
    // (Spaces hang; spaces after a dash belong to its line.)
    if (ink > 0 && lines.at(-1)!.length + ink > band) lines.push('');
    lines[lines.length - 1] += piece;
  }
  return lines;
}

it.each([
  ['one run', undefined], ['runs of two colours', '<w:color w:val="C00000"/>'], ['regular and bold runs', '<w:b/>'],
] as const)('fills lines up to the last dash or space that fits (%s)', (_name, alternate) => {
  const next = random(2545);
  const pick = <T>(values: readonly T[]): T => values[Math.floor(next() * values.length)]!;
  const failures: unknown[] = [];
  let checked = 0;
  for (let sample = 0; sample < 1200; sample += 1) {
    let text = '';
    for (let length = 3 + Math.floor(next() * 25); length > 0; length -= 1) {
      text += pick(['a', 'a', 'a', 'b', '1', '-', '-', '\u2013', '\u2014', ' ']);
    }
    text = text.trim() || '-';
    const parts = [''];
    for (const character of text) {
      // (A run that begins with a space is a sequence of its own, WORD_SOURCE_RUN_SPACE_SEQUENCE.)
      if (alternate !== undefined && parts.at(-1) !== '' && character !== ' ' && next() < 0.3) parts.push('');
      parts[parts.length - 1] += character;
    }
    const band = 4 + Math.floor(next() * 9);
    const options: Options = { widthPt: 10 * band, ...(next() < 0.5 ? { table: true } : {}) };
    const expected = greedy(text, band);
    if (expected === undefined) continue;
    checked += 1;
    const lines = paragraphLayouts(parse(runs(parts, '', alternate), options))[0]!.lines.map(lineText);
    if (lines.join('|') !== expected.join('|')) failures.push({ parts, band, lines, expected });
  }
  expect(failures.slice(0, 10)).toEqual([]);
  expect(checked).toBeGreaterThan(800);
}, 120_000);
