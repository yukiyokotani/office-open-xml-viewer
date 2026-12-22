import { beforeAll, expect, it } from 'vitest';
import {
  initParser, lineText, paragraphLayouts, parse, runs, type Options,
} from './test-support/one-paragraph-layout.test-support.js';

// WORD_DASH_LINE_BREAKS over seeded texts of letters, digits, dashes and
// spaces, compared with the rule written down on its own: a line ends after
// spaces or after a dash that breaks words in the document and nowhere else,
// and is filled greedily; where no dash breaks, a word wider than the line is
// cut where the line is full.

beforeAll(initParser);

function random(seed: number): () => number {
  let state = seed;
  return () => (state = (Math.imul(state, 1664525) + 1013904223) >>> 0) / 2 ** 32;
}

/** The lines of `text` in a band of `band` characters, broken into pieces
 * after spaces and the characters of `dashes`; undefined where such a dash
 * leaves a piece wider than the band (the established kinsoku table then
 * applies). */
function greedy(text: string, band: number, dashes: string): string[] | undefined {
  const lines = [''];
  for (let piece of text.match(new RegExp(`[^ ${dashes}]*(?:${dashes && `[${dashes}]|`} +|$)`, 'gu'))!) {
    let ink = piece.trimEnd().length;
    if (ink > band) {
      if (dashes !== '') return undefined;
      if (lines.at(-1) === '') lines.pop();
      for (; ink > band; ink -= band) { lines.push(piece.slice(0, band)); piece = piece.slice(band); }
      lines.push('');
    }
    // (Spaces hang; spaces after a dash belong to its line.)
    if (ink > 0 && lines.at(-1)!.length + ink > band) lines.push('');
    lines[lines.length - 1] += piece;
  }
  return lines;
}

const COMPRESS = '<w:characterSpacingControl w:val="compressPunctuation"/>';
const DOCUMENTS: readonly (readonly [string, string, Options])[] = [
  ['mode 15', '\\u2013\\u2014-', {}],
  ['mode 14, compressing', '\\u2013', { compatibilityMode: 14, settings: COMPRESS }],
  ['mode 12, compressing', '', { compatibilityMode: 12, settings: COMPRESS }],
];
const RUNS: readonly (readonly [string, string | undefined])[] = [
  ['one run', undefined], ['runs of two colours', '<w:color w:val="C00000"/>'], ['regular and bold runs', '<w:b/>'],
];

it.each(DOCUMENTS.flatMap(([document, dashes, settings]) => RUNS.map(([name, alternate]) =>
  [document, name, dashes, settings, alternate] as const)),
)('fills lines up to the last dash or space that fits (%s, %s)', (_document, _name, dashes, settings, alternate) => {
  const next = random(2545);
  const pick = <T>(values: readonly T[]): T => values[Math.floor(next() * values.length)]!;
  const failures: unknown[] = [];
  let checked = 0;
  for (let sample = 0; sample < 1200; sample += 1) {
    let text = '';
    for (let length = 3 + Math.floor(next() * 25); length > 0; length -= 1) {
      // (A compressing document narrows its spaces, WORD_COMPRESSED_SPACE_LINE_FIT.)
      text += pick(['a', 'a', 'a', 'b', '1', '-', '-', '\u2013', '\u2014', settings.settings ? 'b' : ' ']);
    }
    text = text.trim() || '-';
    const parts = [''];
    for (const character of text) {
      // (A run that begins with a space is a sequence of its own, WORD_SOURCE_RUN_SPACE_SEQUENCE.)
      if (alternate !== undefined && parts.at(-1) !== '' && character !== ' ' && next() < 0.3) parts.push('');
      parts[parts.length - 1] += character;
    }
    const band = 4 + Math.floor(next() * 9);
    const options: Options = { ...settings, widthPt: 10 * band, ...(next() < 0.5 ? { table: true } : {}) };
    const expected = greedy(text, band, dashes);
    if (expected === undefined) continue;
    checked += 1;
    const lines = paragraphLayouts(parse(runs(parts, '', alternate), options))[0]!.lines.map(lineText);
    if (lines.join('|') !== expected.join('|')) failures.push({ parts, band, lines, expected });
  }
  expect(failures.slice(0, 10)).toEqual([]);
  expect(checked).toBeGreaterThan(dashes === '' ? 1199 : 400);
}, 120_000);
