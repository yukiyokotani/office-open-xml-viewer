import { expect, it } from 'vitest';
import type { TextRunData } from '@silurus/ooxml-core';
import { layoutParagraph } from './renderer.js';
import type { Paragraph } from './types.js';

function textRun(text: string): TextRunData {
  return {
    type: 'text', text, bold: null, italic: null, underline: false,
    strikethrough: false, fontSize: 20, color: '000000', fontFamily: 'Arial',
  };
}

function lineTexts(runs: Paragraph['runs']): string[] {
  const context = {
    font: '', measureText: (text: string) => ({ width: text.length * 10 }),
  } as unknown as CanvasRenderingContext2D;
  const paragraph = {
    alignment: 'l', marL: 0, marR: 0, indent: 0,
    spaceBefore: null, spaceAfter: null, spaceLine: null, lvl: 0,
    bullet: { type: 'none' }, defFontSize: null, defColor: null,
    defBold: null, defItalic: null, defFontFamily: null, tabStops: [],
    eaLnBrk: true, runs,
  } as Paragraph;
  return layoutParagraph(context, paragraph, 200, 20, '000000', 1, 0).map((line) =>
    line.segments.map((segment) => segment.math?.display ? '[equation]' : segment.text).join(''));
}

const equation = { type: 'math', nodes: [], display: true } as unknown as Paragraph['runs'][number];

it('keeps a display equation in the line of the text beside it', () => {
  expect(lineTexts([textRun('before'), equation, textRun('after')]))
    .toEqual(['before[equation]after']);
});

it('adds no empty line after a display equation that ends its paragraph or its line', () => {
  const lineBreak = { type: 'break' } as Paragraph['runs'][number];
  expect(lineTexts([equation])).toEqual(['[equation]']);
  expect(lineTexts([equation, lineBreak, textRun('after')]))
    .toEqual(['[equation]', 'after']);
  expect(lineTexts([equation, textRun(''), lineBreak])).toEqual(['[equation]']);
  // PowerPoint's PDF: only a single last break; two give two empty lines.
  expect(lineTexts([equation, lineBreak, lineBreak])).toEqual(['[equation]', '', '']);
  expect(lineTexts([textRun('text'), lineBreak])).toEqual(['text', '']);
});
