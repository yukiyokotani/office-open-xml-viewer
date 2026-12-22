import { describe, expect, it } from 'vitest';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import { makeRecordingCanvas } from './test-support/recording-canvas.test-support.js';
import { trackedCursivePieces, type CursiveBox } from './layout/cursive-tracking.js';
import { createFontResolver } from './layout/font-service.js';
import { createTextLayoutService, sequenceProbeShapeRequest, type TextShapeRequest } from './layout/text.js';
import { eastAsianUprightPaintOps } from './layout/vertical-glyph-orientation.js';
import { paintLayoutPage } from './paint/canvas-page.js';
import { countSpacingCharacters, textSpacingAdvance } from './character-spacing.js';
import type { TextPlacement } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxTextRun, SectionProps } from './types';

// #1981: a tracked cursive run paints each letter at its tracked pen in its
// joined form. The stub face shapes like a real one: a letter's advance
// depends on whether it joins on either side, lam-alef is one ligature, and
// join controls draw nothing.
const Z = '\u200D';
const DUAL = 'بيتسملحهكن\u0640';
const RIGHT = 'اد';

interface Face {
  /** A word that is one narrower glyph. */
  readonly ligature?: string;
  /** Whole words ink higher than their letters. */
  readonly raised?: boolean;
  /** Every letter has one form, whatever it joins. */
  readonly formless?: boolean;
  /** The engine applies letterSpacing between joined letters. */
  readonly spacesJoins?: boolean;
}

/** 10-unit em: isolated 8, one join 6, two joins 4; lam-alef ligature 7. */
function shape(text: string, face: Face = {}, letterSpacingPt = 0): CursiveBox {
  let advancePt = 0;
  const units = [...text];
  const letter = (at: number, step: number): string | undefined => {
    let index = at + step;
    while (/\p{M}/u.test(units[index] ?? '')) index += step;
    return units[index];
  };
  const joinsNext = (character?: string) => character !== undefined && (DUAL.includes(character) || character === Z);
  const joinsPrevious = (character?: string) => character !== undefined
    && (DUAL.includes(character) || RIGHT.includes(character) || character === Z);
  for (let index = 0; index < units.length; index += 1) {
    const unit = units[index]!;
    if (unit === Z || /\p{M}/u.test(unit)) continue;
    if (!DUAL.includes(unit) && !RIGHT.includes(unit)) { advancePt += 5; continue; }
    if (face.spacesJoins) advancePt += letterSpacingPt;
    if (unit === 'ل' && letter(index, 1) === 'ا') { advancePt += 7; index += 1; continue; }
    const joins = Number(joinsNext(letter(index, -1))) + Number(joinsNext(unit) && joinsPrevious(letter(index, 1)));
    advancePt += face.formless ? 6 : 8 - 2 * joins;
  }
  if (face.ligature && text.includes(face.ligature)) advancePt -= 3;
  return {
    advancePt, xMinPt: 0, xMaxPt: advancePt,
    ascentPt: face.raised && text.includes('محمد') ? 9 : 7, descentPt: 2,
  };
}

function plan(text: string, pitchPt: number, face: Face = {}, scaleX = 1, elongated = false, asked: string[] = []) {
  const spacingPt = (part: string) => textSpacingAdvance(part, 0, pitchPt, pitchPt);
  return trackedCursivePieces({
    text, direction: 'rtl', scaleX, fontSizePt: 10, spacingPt, elongated,
    boxAdvancePt: Math.max(0, shape(text, face).advancePt * scaleX + spacingPt(text)),
    measure: (part, letterSpacingPt) => {
      asked.push(part);
      return shape(part, face, letterSpacingPt);
    },
  })?.map((piece) => [piece.text, piece.offsetPt]);
}

describe('#1981 the pitch of a cursive letter', () => {
  it('gives a lam-alef one pitch, also where its letters are counted apart', () => {
    expect(countSpacingCharacters('سلام')).toEqual({ scalars: 4, pitchBearing: 3 });
    expect(countSpacingCharacters('سلام', 1, 2).pitchBearing).toBe(1);
    expect(countSpacingCharacters('سلام', 2, 3).pitchBearing).toBe(0);
    // A mark on the lam does not part the ligature; U+200C does.
    expect(countSpacingCharacters('لَا', 2, 3).pitchBearing).toBe(0);
    expect(countSpacingCharacters('ل\u200Cا', 2, 3).pitchBearing).toBe(1);
    expect(countSpacingCharacters('باب').pitchBearing).toBe(3);
  });
});

describe('#1981 tracked cursive pieces', () => {
  it('places every joined form at its expanded pen, right to left', () => {
    // محمد: 6+4+4+6 = 20, +3 each: pens from the right edge (32) 0, 9, 16, 23.
    expect(plan('محمد', 3)).toEqual([
      [`م${Z}`, 26], [`${Z}ح${Z}`, 19], [`${Z}م${Z}`, 12], [`${Z}د`, 3],
    ]);
  });

  it('places condensed letters above the floor at their signed pens', () => {
    expect(plan('محمد', -1)).toEqual([
      [`م${Z}`, 10], [`${Z}ح${Z}`, 7], [`${Z}م${Z}`, 4], [`${Z}د`, -1],
    ]);
  });

  it.each([{}, { spacesJoins: true }])('stacks letters condensed past their advance on one right edge (%o)', (face) => {
    // Every pen stays at the right edge (0): each glyph ends there.
    expect(plan('محمد', -20, face)).toEqual([
      [`م${Z}`, -6], [`${Z}ح${Z}`, -4], [`${Z}م${Z}`, -4], [`${Z}د`, -6],
    ]);
  });

  it('keeps a mark with its base and lam-alef as one ligature with one pitch', () => {
    expect(plan('بِلا', 3)).toEqual([[`بِ${Z}`, 13], [`${Z}لا`, 3]]);
  });

  it('adds no control where the letters do not join', () => {
    // د joins only backwards. A bracket beside a control is drawn unmirrored.
    expect(plan('ادب', 3)?.map(([text]) => text)).toEqual(['ا', 'د', 'ب']);
    expect(plan('(اد)', 3)?.map(([text]) => text)).toEqual(['(', 'ا', 'د', ')']);
  });

  it('leaves text that holds a left-to-right part or a bidi control to the engine', () => {
    expect(plan('ب 12', 2)).toBeUndefined();
    expect(plan('\u202Bبد\u202C', 2)).toBeUndefined();
  });

  it('scales glyph advances but not the pitch', () => {
    expect(plan('محمد', 3, {}, 2)!.map(([, offset]) => offset)).toEqual([40, 29, 18, 3]);
  });

  it('draws the text whole, from its reading start, where its letters cannot replace it', () => {
    // A ligature of the word, a glyph the face raises in it, a face without
    // joined forms: 17 or 20 or 24 wide in a box four pitches wider.
    expect(plan('محمد', 3, { ligature: 'محمد' })).toEqual([['محمد', 12]]);
    expect(plan('محمد', 3, { raised: true })).toEqual([['محمد', 12]]);
    expect(plan('محمد', 3, { formless: true })).toEqual([['محمد', 12]]);
  });

  it('connects the kashidas of justification to each other and to the next letter', () => {
    // ب 6, then two kashidas of 4 and their pitches of 3, then د 6.
    const pieces = plan('ب\u0640\u0640د', 3, {}, 1, true)!;
    const kashidas = pieces.filter(([text]) => String(text).includes('\u0640')).map(([, offset]) => Number(offset));
    const ink = kashidas.sort((left, right) => left - right).map((offset) => [offset, offset + 4]);
    expect(ink[0]![0]).toBe(9); // The right edge of د: its box is 0-9, its pitch 0-3.
    expect(ink.at(-1)![1]).toBe(23); // One pitch left of ب, which is at 26-32.
    for (const [index, [start]] of ink.slice(1).entries()) expect(start).toBeLessThanOrEqual(ink[index]![1]!);
  });

  // WebKit draws a marked letter beside a join control off its baseline in
  // some faces and a lone bracket unmirrored, with unchanged metrics: nothing
  // measured afterwards could reject such a unit.
  it('asks an engine that spaces joined letters for no separate unit', () => {
    const asked: string[] = [];
    for (const text of ['محمد', 'مُحَمَّدٌ', '(محمد)', 'سلام']) {
      for (const pitchPt of [6, 0.75, -0.5]) {
        expect(plan(text, pitchPt, { spacesJoins: true }, 1, false, asked)?.length).toBeUndefined();
      }
    }
    for (const text of ['مُحَمَّدٌ', '(محمد)']) {
      expect(plan(text, -20, { spacesJoins: true }, 1, false, asked)).toBeUndefined();
    }
    expect(asked.filter((text) => /[\u200C\u200D]/u.test(text) && /[^\p{L}\u0640\u200D]/u.test(text))).toEqual([]);
    expect(asked).not.toContain('(');
  });
});

const section: SectionProps = {
  pageWidth: 400, pageHeight: 400,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
};

function context(face: Face = {}, asked: string[] = []): CanvasRenderingContext2D {
  let font = '10px serif';
  let direction: CanvasDirection = 'ltr';
  return {
    get direction() { return direction; },
    set direction(value: CanvasDirection) { direction = value; },
    textAlign: 'start',
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    measureText(this: { letterSpacing: string }, text: string) {
      asked.push(text);
      const scale = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)![1]!) / 10;
      // In a left-to-right paragraph the outer join controls take its level
      // and are shaped apart from the letters (Chromium, Firefox).
      const shaped = shape(direction === 'rtl' ? text : text.replace(/^\u200D|\u200D$/gu, ''),
        face, parseFloat(this.letterSpacing) / scale);
      return {
        width: shaped.advancePt * scale,
        fontBoundingBoxAscent: 8 * scale, fontBoundingBoxDescent: 2 * scale,
        actualBoundingBoxAscent: 7 * scale, actualBoundingBoxDescent: 2 * scale,
        actualBoundingBoxLeft: 0, actualBoundingBoxRight: shaped.advancePt * scale,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

function layout(text: string, charSpacing: number | undefined, page: Partial<SectionProps> = {}, extra: Partial<DocxTextRun> = {}, alignment = 'left', canvas = context()) {
  const run = {
    type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null, rtl: true, ...(charSpacing ? { charSpacing } : {}), ...extra,
  } as unknown as DocParagraph['runs'][number];
  const paragraph = {
    type: 'paragraph', alignment, indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: [run], defaultFontSize: 20, defaultFontFamily: 'NotInMetrics', bidi: true,
  } as unknown as BodyElement;
  return layoutBodyModel([paragraph], { ...section, ...page } as SectionProps, canvas);
}

function placement(result: ReturnType<typeof layout>): TextPlacement {
  const node = result.pages[0]!.layers.body[0]!;
  if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
  return node.lines[0]!.placements.find((item): item is TextPlacement => item.kind === 'text')!;
}

describe('#1981 tracked cursive runs in the document pipeline', () => {
  it.each([
    ['horizontal', {}],
    ['sideways vertical', { textDirection: 'tbRl' }],
  ] as const)('retains the pieces beside the unchanged contextual operation (%s)', (_name, page) => {
    const text = placement(layout('محمد', 3, page as Partial<SectionProps>));
    expect(text.paintOps.map((op) => [op.text, op.letterSpacingPt])).toEqual([['محمد', 3]]);
    // Twice the 10-unit em; the last piece keeps its own pitch behind it.
    expect(text.paintOps[0]!.joinedPieces?.map((piece) => [piece.text, piece.offsetPt])).toEqual([
      [`م${Z}`, 40], [`${Z}ح${Z}`, 29], [`${Z}م${Z}`, 18], [`${Z}د`, 3],
    ]);
    expect(text.advancePt).toBeCloseTo(52, 9);
  });

  it.each(['مُحَمَّدٌ', '(محمد)'])('keeps the operation and its probes in an engine that spaces joined letters (%s)', (text) => {
    for (const spacing of [3, 0.75, -0.5]) {
      const asked: string[] = [];
      const word = placement(layout(text, spacing, {}, {}, 'left', context({ spacesJoins: true }, asked)));
      expect(word.paintOps.map((op) => [op.text, op.letterSpacingPt, op.joinedPieces])).toEqual([[text, spacing, undefined]]);
      expect(asked.filter((part) => /[\u200C\u200D]/u.test(part))).toEqual([]);
    }
  });

  it('places the words of a justified line, whose cells carry no shaping request', () => {
    const node = layout(Array(12).fill('محمد').join(' '), 3, {}, {}, 'both').pages[0]!.layers.body[0]!;
    if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
    expect(node.lines.length).toBeGreaterThan(1);
    const words = node.lines.flatMap((line) => line.placements)
      .flatMap((item) => item.kind === 'text' ? item.paintOps : []).filter((op) => op.text.trim() !== '');
    expect(words).toHaveLength(12);
    expect(words.map((op) => op.joinedPieces?.length)).toEqual(Array(12).fill(4));
  });

  it.each([3, -1])('starts the pens of an elongated (kashida) word at its widened right edge (%s pt)', (spacing) => {
    const node = layout(Array(12).fill('سلام').join(' '), spacing, { pageWidth: 200 }, {}, 'highKashida')
      .pages[0]!.layers.body[0]!;
    if (node.kind !== 'paragraph') throw new Error('expected a paragraph');
    const elongated = node.lines.flatMap((line) => line.placements).filter((item): item is TextPlacement =>
      item.kind === 'text' && item.paintOps.some((op) => op.sourceMapping === 'kashida'));
    expect(elongated.length).toBeGreaterThan(0);
    for (const line of node.lines) {
      const words = line.placements.filter((item): item is TextPlacement =>
        item.kind === 'text' && item.paintOps.some((op) => op.sourceMapping === 'kashida'));
      if (words.length === 0) continue; // The last line is not justified.
      const extents = words.map((word) => {
        const op = word.paintOps.find((item) => item.sourceMapping === 'kashida')!;
        const pieces = op.joinedPieces!;
        const x = word.origin.xPt + op.offset.xPt;
        const last = pieces.at(-1)!;
        return { left: x + last.offsetPt, right: x + pieces[0]!.offsetPt + shape(pieces[0]!.text).advancePt * 2 };
      });
      // The first word of the line ends at the margin; none leaves the column.
      expect(Math.max(...extents.map((extent) => extent.right))).toBeCloseTo(180, 6);
      expect(Math.min(...extents.map((extent) => extent.left))).toBeGreaterThanOrEqual(20 + Math.min(0, spacing));
    }
  });

  it('passes the paragraph to its probes as it is, building no copy per probe', () => {
    const paragraph = 'محمد سلام שלום';
    const word = { text: 'سلام', substituteContext: { text: paragraph, offset: 5 } } as TextShapeRequest;
    expect(sequenceProbeShapeRequest(word, `س${Z}`)).toMatchObject({
      text: `س${Z}`, sequenceText: paragraph, substituteContext: { text: `سلامس${Z}`, offset: 4 },
    });
  });

  it.each(['محمد', 'محمد،', 'محـمد', 'محمد١٢'])('keeps the probes of %s on its script-scoped substitute', (text) => {
    // Alone, a leading ZWJ, a comma or a digit proves no script.
    const service = createTextLayoutService({
      fonts: createFontResolver([{ requestedFamily: 'Traditional Arabic', resolvedFamily: 'Noto Naskh Arabic',
        source: 'substitute', script: 'arabic' }], { scriptScopedFamilies: { 'traditional arabic': {
        script: 'arabic', substituteFamilies: ['Noto Naskh Arabic'] } } }),
      measurer: { fingerprint: 'scoped', measure: () => ({ advancePt: 1, ascentPt: 7, descentPt: 2 }) },
    });
    const family = 'Traditional Arabic';
    const word: TextShapeRequest = { text, fontSizePt: 10, substituteContext: { text: `a ${text}`, offset: 2 },
      fonts: { ascii: family, highAnsi: family, eastAsia: family, complexScript: family } };
    const routes = (request: TextShapeRequest) =>
      [...new Set(service.shape(request).spans.map((span) => span.fontRoute.fingerprint))];
    const own = routes(word);
    expect(own).toHaveLength(1);
    for (const letter of text) expect(routes(sequenceProbeShapeRequest(word, `${Z}${letter}`))).toEqual(own);
  });

  it('leaves text pitched by the character grid alone as it was', () => {
    const grid = { docGridType: 'linesAndChars', docGridLinePitch: 18, docGridCharSpace: 8192 } as Partial<SectionProps>;
    const plain = placement(layout('محمد', undefined, grid));
    expect(plain.paintOps[0]!.letterSpacingPt).not.toBe(0);
    expect(plain.paintOps[0]!.joinedPieces).toBeUndefined();
    expect(placement(layout('محمد', 3, grid)).paintOps[0]!.joinedPieces).toHaveLength(4);
  });

  it('gives no piece to the per-cluster operations of an upright frame', () => {
    const operations = eastAsianUprightPaintOps(placement(layout('محمد', 3)));
    expect(operations).toHaveLength(4);
    expect(operations.every((op) => op.joinedPieces === undefined)).toBe(true);
  });

  it.each([
    ['untracked', undefined, {}],
    ['fitted (w:fitText)', undefined, { fitTextVal: 80, fitTextId: 1 } as Partial<DocxTextRun>],
  ] as const)('plans nothing for %s cursive text', (_name, spacing, extra) => {
    expect(placement(layout('محمد', spacing, {}, extra)).paintOps.every((op) => op.joinedPieces === undefined)).toBe(true);
  });

  it('draws the pieces without Canvas tracking at their retained offsets', async () => {
    const result = layout('محمد', 3);
    const { canvas, fills } = makeRecordingCanvas();
    await paintLayoutPage(result, 0, canvas, { dpr: 1, scale: 1 });
    const originPt = placement(result).origin.xPt;
    expect(fills.map((fill) => [fill.text, fill.x, fill.letterSpacing])).toEqual([
      [`م${Z}`, originPt + 40, '0px'], [`${Z}ح${Z}`, originPt + 29, '0px'],
      [`${Z}م${Z}`, originPt + 18, '0px'], [`${Z}د`, originPt + 3, '0px'],
    ]);
  });
});
