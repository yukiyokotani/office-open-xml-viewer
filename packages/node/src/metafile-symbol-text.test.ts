import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { playWmf } from '@silurus/ooxml-core';
import { playEmf } from '../../core/src/image/emf';
import { symbolCodeCoverage } from '../../core/src/image/wmf-text';
import { symbolFixtureFontBytes } from '../../core/src/testing/symbol-font-fixture';
import { loadSkiaForTests } from './test-imports';

const skia = await loadSkiaForTests();
const { Canvas, FontLibrary } = (skia ?? {}) as typeof import('skia-canvas');

const FIRST = 0x21;
const LAST = 0x7e;
/** A noncharacter: no face draws it, so its pixels are the missing-glyph ones. */
const UNDRAWN = '\u{10fffe}';

const u16 = (value: number) => [value & 0xff, (value >> 8) & 0xff];
const u32 = (value: number) => [...u16(value & 0xffff), ...u16(value >>> 16)];

/** SYMBOL_CHARSET TEXTOUT of `text` in `face`, as Equation Editor writes it. */
function symbolWmf(face: string, text: string): Uint8Array {
  const record = (fn: number, params: number[]) => [...u32(3 + params.length / 2), ...u16(fn), ...params];
  const faceBytes = [...`${face}\0`].map((char) => char.charCodeAt(0));
  if (faceBytes.length % 2) faceBytes.push(0);
  const codes = [...text].map((char) => char.charCodeAt(0));
  if (codes.length % 2) codes.push(0);
  return new Uint8Array([
    ...u16(1), ...u16(9), ...u16(0x300), ...u32(0), ...u16(1), ...u32(0), ...u16(0),
    ...record(0x020c, [...u16(100), ...u16(100)]),
    ...record(0x02fb, [...u16(-32), ...u16(0), ...u16(0), ...u16(0), ...u16(400), 0, 0, 0, 2, 0, 0, 0, 0, ...faceBytes]),
    ...record(0x012d, u16(0)),
    ...record(0x0521, [...u16(text.length), ...codes, ...u16(10), ...u16(10)]),
    ...record(0, []),
  ]);
}

/** The same text as an EMF record, whose symbol codes are U+F000 + code. */
function symbolEmf(face: string, text: string): Uint8Array {
  const record = (type: number, body: number[]) => [...u32(type), ...u32(8 + body.length), ...body];
  const zeros = (count: number) => new Array<number>(count).fill(0);
  const header = record(1, [
    ...u32(0), ...u32(0), ...u32(100), ...u32(100), ...u32(0), ...u32(0), ...u32(2646), ...u32(2646),
    ...u32(0x464d4520), ...u32(0x10000), ...u32(0), ...u32(5), ...u16(2), ...u16(0),
    ...u32(0), ...u32(0), ...u32(0), ...u32(1000), ...u32(1000), ...u32(265), ...u32(265),
  ]);
  const faceUnits = [...face.padEnd(32, '\0')].flatMap((char) => u16(char.charCodeAt(0)));
  const font = record(82, [
    ...u32(1), ...u32(-32), ...zeros(12), ...u32(400), 0, 0, 0, 2, 0, 0, 0, 0, ...faceUnits, ...zeros(228),
  ]);
  const chars = [...text].flatMap((char) => u16(0xf000 + char.charCodeAt(0)));
  while (chars.length % 4) chars.push(0);
  const textOut = record(84, [
    ...zeros(16), ...u32(1), ...u32(0x3f800000), ...u32(0x3f800000),
    ...u32(10), ...u32(10), ...u32(text.length), ...u32(76), ...u32(0), ...zeros(16), ...u32(0), ...chars,
  ]);
  return new Uint8Array([
    ...header, ...font, ...record(37, u32(1)), ...textOut, ...record(14, [...u32(0), ...u32(0), ...u32(20)]),
  ]);
}

/** A 2D context of a Node canvas that also records the text it paints. */
function recording() {
  const context = new Canvas(100, 100).getContext('2d') as unknown as CanvasRenderingContext2D;
  const painted: string[] = [];
  const fillText = context.fillText.bind(context);
  context.fillText = (text: string, x: number, y: number) => { painted.push(text); fillText(text, x, y); };
  return { context, painted };
}

function pixels(font: string, text: string): Buffer {
  const context = new Canvas(200, 200).getContext('2d');
  context.font = font;
  context.fillText(text, 60, 130);
  return Buffer.from(context.getImageData(0, 0, 200, 200).data.buffer);
}

// A Node canvas has no FontFaceSet and so no route sentinels. Its text metrics
// place the box of a system fallback glyph by the primary face, so a code that
// no face draws measures differently in every family.
describe.skipIf(!skia)('symbol text of metafiles on a Node canvas', () => {
  let directory: string;
  // The conversion tables go by family name: the `Symbol` here is a face with
  // a Unicode cmap only, like the one macOS installs.
  const faces = [
    ['Ooxml Unicode Fixture', 'unicode'], ['Ooxml Symbol Fixture', 'symbol'], ['Symbol', 'unicode'], ['Wingdings', 'symbol'],
  ] as const;

  beforeAll(() => {
    directory = mkdtempSync(join(tmpdir(), 'ooxml-symbol-'));
    faces.forEach(([name, cmap], index) => {
      const file = join(directory, `${index}.ttf`);
      writeFileSync(file, symbolFixtureFontBytes({ cmap, first: FIRST, last: LAST, name }));
      FontLibrary.use(name, [file]);
    });
  });

  afterAll(() => {
    FontLibrary.reset();
    rmSync(directory, { recursive: true, force: true });
  });

  it.each(faces)('judges each code of %s (%s cmap) by what the canvas paints', (face) => {
    const { context } = recording();
    const drawn = symbolCodeCoverage(context, face, '');
    const font = `64px "${face}"`;
    const undrawn = pixels(font, UNDRAWN);
    // (A face of the host may draw the private use area; it does so in any family.)
    const byFace = (text: string) => {
      const painted = pixels(font, text);
      return !painted.equals(undrawn) && !painted.equals(pixels('64px "Ooxml Absent Fixture"', text));
    };
    const codes = Array.from({ length: LAST - FIRST + 1 }, (_, index) => FIRST + index);
    expect(codes.map(drawn)).toEqual(codes.map((code) => byFace(String.fromCharCode(0xf000 + code))));
  });

  it('finds no code in a face that is not installed', () => {
    const { context } = recording();
    const drawn = symbolCodeCoverage(context, 'Ooxml Absent Fixture', '');
    for (let code = FIRST; code <= LAST; code++) expect(drawn(code)).toBe(false);
  });

  const play = {
    WMF: (face: string, text: string) => {
      const { context, painted } = recording();
      playWmf(symbolWmf(face, text), context, 100, 100);
      return painted.join('');
    },
    EMF: (face: string, text: string) => {
      const { context, painted } = recording();
      playEmf(symbolEmf(face, text), context, 100, 100);
      return painted.join('');
    },
  };

  it.each(['WMF', 'EMF'] as const)('paints %s symbol codes as Unicode when the face cannot draw them', (kind) => {
    expect(play[kind]('Symbol', '=')).toBe('=');
    expect(play[kind]('Symbol', '-')).toBe('−');
  });

  it.each(['WMF', 'EMF'] as const)('keeps %s symbol codes in a symbol face that draws them', (kind) => {
    expect(play[kind]('Wingdings', 'l')).toBe('\uf06c');
  });
});
