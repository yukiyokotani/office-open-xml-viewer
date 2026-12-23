import { describe, expect, it } from 'vitest';
import type { TextRunData } from '@silurus/ooxml-core';
import { emptyEastAsianSlotCjkLang } from './east-asian-default.js';
import { layoutParagraph } from './renderer.js';
import type { Paragraph } from './types.js';

// Issue #1627 controls D (PowerPoint reference PDF engine): a run whose East
// Asian or complex-script slot has no face.
describe('PowerPoint application default faces', () => {
  it('resolves an empty East Asian slot\'s language from run data, never a face', () => {
    expect(emptyEastAsianSlotCjkLang('日本語', 'ja-JP', 'sc')).toBe('jp');
    expect(emptyEastAsianSlotCjkLang('简体', 'zh-CN', 'jp')).toBe('sc');
    expect(emptyEastAsianSlotCjkLang('日本語かな', 'en-US', 'sc')).toBe('jp');
    expect(emptyEastAsianSlotCjkLang('漢字', 'en-US', 'tc')).toBe('tc');
    expect(emptyEastAsianSlotCjkLang('漢字', null, undefined)).toBe(null);
  });
});

function measuringContext(): CanvasRenderingContext2D {
  let font = '';
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    measureText: (text: string) => ({
      width: [...text].length * 10,
      actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
      fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
    } as TextMetrics),
  } as unknown as CanvasRenderingContext2D;
}

function paragraph(runs: TextRunData[]): Paragraph {
  return {
    alignment: 'l', marL: 0, marR: 0, indent: 0,
    spaceBefore: null, spaceAfter: null, spaceLine: null, lvl: 0,
    bullet: { type: 'none' }, defFontSize: null, defColor: null,
    defBold: null, defItalic: null, defFontFamily: null, tabStops: [],
    eaLnBrk: true, runs,
  } as Paragraph;
}

function run(text: string, extra: Partial<TextRunData> = {}): TextRunData {
  return {
    type: 'text', text, bold: null, italic: null, underline: false,
    strikethrough: false, fontSize: 20, color: '000000', fontFamily: 'Corbel', ...extra,
  };
}

describe('layoutParagraph East Asian / complex-script faces', () => {
  const fonts = (runs: TextRunData[]) => layoutParagraph(measuringContext(), paragraph(runs), 2000, 20, '000000', 1, 0)
    .flatMap((line) => line.segments.map((s) => [s.text, s.font] as const));

  it('paints an empty East Asian slot with the Latin stack and the run language\'s CJK chain', () => {
    const segments = fonts([run('Hxg 日本語', { lang: 'ja-JP' })]);
    expect(segments[0][1]).toMatch(/^\d+px "Corbel"/u);
    const ea = segments.find(([text]) => text.includes('日本語'))?.[1] ?? '';
    // No application tier face is named for the empty slot.
    expect(ea).toMatch(/^\d+px "Corbel", /u);
    expect(ea).not.toMatch(/MS Gothic|JhengHei|Malgun/u);
    expect(ea).toContain('"Noto Sans JP"');
    const chinese = fonts([run('简体中文', { lang: 'zh-CN' })])[0][1];
    expect(chinese.indexOf('"Noto Sans SC"')).toBeGreaterThan(-1);
    expect(chinese.indexOf('"Noto Sans SC"')).toBeLessThan(chinese.indexOf('"Noto Sans JP"'));
  });

  it('reads each slot\'s own font data when two slots name one face', () => {
    const attributes = {
      latin: { typeface: 'Shared Face', charset: '0' },
      ea: { typeface: 'Shared Face', charset: '-122' },
    };
    const segments = fonts([run('A漢', {
      fontFamily: 'Shared Face', fontFamilyEa: 'Shared Face', characterChildAttributes: attributes,
    })]);
    const ea = segments.find(([text]) => text.includes('漢'))?.[1] ?? '';
    expect(ea).toMatch(/^\d+px "Shared Face", "Noto Sans SC"/u);
  });

  it('keeps a resolved East Asian face and paints an empty complex-script slot with the Latin stack', () => {
    const segments = fonts([run('日本 עב ไท', { fontFamilyEa: 'Yu Mincho' })]);
    expect(segments.find(([text]) => text.includes('日本'))?.[1]).toMatch(/^\d+px "Yu Mincho"/u);
    const hebrew = segments.find(([text]) => text.includes('עב'))?.[1] ?? '';
    const thai = segments.find(([text]) => text.includes('ไท'))?.[1] ?? '';
    // No application default face is named: the run's Latin face leads, and
    // the script's library fallback precedes the class's Latin face and the
    // generic for that text.
    expect(hebrew).toMatch(/^\d+px "Corbel", "Noto Sans", "Noto Sans Hebrew", "Arial", sans-serif/u);
    expect(thai).toMatch(/^\d+px "Corbel", "Noto Sans", "Noto Sans Thai", "Arial", sans-serif/u);
    for (const font of [hebrew, thai]) expect(font).not.toMatch(/Angsana|Mangal|Latha/u);
    // An authored cs face leads its own text.
    const authored = fonts([run('עב', { fontFamilyCs: 'David' })])[0][1];
    expect(authored).toMatch(/^\d+px "David", /u);
  });

  it('draws symbols and CJK-language curly quotes in a resolved East Asian face (#1653)', () => {
    const face = (text: string, lang: string, extra: Partial<TextRunData> = { fontFamilyEa: 'Yu Gothic' }) =>
      fonts([run(`A${text}`, { lang, ...extra })]).find(([t]) => t.includes(text))?.[1];
    for (const symbol of ['§', '¨', '°', '±', '´', '×', '÷', '⁇', '①', '⓿', '■', '◯', '★', '☀', '✓', '➔', '︵']) {
      expect(face(symbol, 'en-US')).toMatch(/^\d+px "Yu Gothic"/u);
    }
    // × ÷ ⁇ ⁈ stay Latin in the measured complex-script languages; § does not.
    for (const value of ['ar-SA', 'he-IL', 'hi-IN', 'th-TH']) {
      expect(face('×', value)).toMatch(/^\d+px "Corbel"/u);
      expect(face('§', value)).toMatch(/^\d+px "Yu Gothic"/u);
    }
    expect(face('“', 'ja-JP')).toMatch(/^\d+px "Yu Gothic"/u);
    expect(face('„', 'zh-CN')).toMatch(/^\d+px "Yu Gothic"/u);
    // Latin under en-US, U+201F in every language, and Latin-slot symbols.
    expect(face('“', 'en-US')).toMatch(/^\d+px "Corbel"/u);
    expect(face('‟', 'ja-JP')).toMatch(/^\d+px "Corbel"/u);
    for (const symbol of ['¶', '…', '→', '─', '▟', '€', 'α', '«']) {
      expect(face(symbol, 'ja-JP')).toMatch(/^\d+px "Corbel"/u);
    }
    // An empty East Asian slot leaves them in the Latin face.
    expect(face('°', 'ja-JP', {})).toMatch(/^\d+px "Corbel"/u);
  });

  it('resolves an East Asian-slot symbol stack from its own cluster (#1653)', () => {
    const symbolFont = (runs: TextRunData[]) => fonts(runs).find(([text]) => text.includes('°'))?.[1];
    const ea = { fontFamilyEa: 'Sakkal Majalla', lang: 'en-US' };
    expect(symbolFont([run('°م', ea)])).toBe(symbolFont([run('°', ea), run('م', ea)]));
  });
});
