import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { ParagraphLayout, TableLayout } from './layout/types.js';
import { canvas, initParser, lineText, paragraphLayouts, parse, parseBody, r } from './test-support/one-paragraph-layout.test-support.js';

// Controls of Windows Word 16.0.20625 (public specimen docx-179). Every
// character is 10 pt wide here.

beforeAll(initParser);

const lines = (text: string, widthPt: number, paragraphProperties: string, compatibilityMode = 15) =>
  paragraphLayouts(parse(r(text), { widthPt, paragraphProperties, compatibilityMode }))[0]!.lines.map(lineText);

describe('WORD_WRAP_OFF_CHARACTER_BREAKS', () => {
  const OFF = '<w:wordWrap w:val="0"/>';
  it.each([14, 15])('breaks a Latin word at any character with w:wordWrap off (mode %d)', (mode) => {
    expect(lines('ab internationalizations', 100, OFF, mode)).toEqual(['ab interna', 'tionalizat', 'ions']);
    expect(lines('ab internationalizations', 100, '', mode)[0]).toBe('ab ');
  });
  it('lets a line begin with a hyphen and keeps a closing mark off it', () => {
    expect(lines('123456789012-345', 120, OFF)).toEqual(['123456789012', '-345']);
    expect(lines('ab cdefghi. jk', 100, OFF)[0]).toBe('ab cdefgh');
  });
  it('breaks across a formatting seam', () => {
    const [paragraph] = paragraphLayouts(parse(r('ab interna') + r('tional', '<w:b/>'), { widthPt: 130, paragraphProperties: OFF }));
    expect(paragraph!.lines.map(lineText)).toEqual(['ab internatio', 'nal']);
  });
});

describe('WORD_JUSTIFIED_INTERWORD_COMPRESSION at a hyphen', () => {
  const BOTH = '<w:jc w:val="both"/>';
  const TEXT = 'a b c d built-in and more words';
  it('judges the piece up to the hyphen where the whole word is refused', () => {
    // "built-" passes 133 pt by 7, a quarter of 40 pt of spaces is 10.
    expect(lines(TEXT, 133, BOTH)[0]).toBe('a b c d built-');
    expect(lines(TEXT, 129, BOTH)[0]).toBe('a b c d ');
  });
  it('judges the rest against the line that ends after the hyphen', () => {
    // 5 pt over with 15 pt left after "built-", then 8 pt over with 12 pt left.
    expect(lines(TEXT, 155, BOTH)[0]).toBe('a b c d built-in ');
    expect(lines(TEXT, 152, BOTH)[0]).toBe('a b c d built-');
  });
  it('leaves a word without a hyphen and an unjustified line alone', () => {
    expect(lines('a b c d builtxin and more words', 152, BOTH)[0]).toBe('a b c d builtxin ');
    expect(lines(TEXT, 133, '')[0]).toBe('a b c d ');
  });
});

describe('wordPunctuationOnDemand on vertical lines', () => {
  // Ideographs 1 em wide; the ink of the marks fills their first half.
  const cjk = () => {
    const context = canvas();
    const measure = context.measureText.bind(context);
    return Object.defineProperty(context, 'measureText', { value: (text: string) => {
      const metrics = measure(text);
      const width = metrics.width * 2;
      return { ...metrics, width, actualBoundingBoxRight: /[、。」]$/u.test(text) ? width - metrics.width / [...text].length : width };
    } });
  };
  it.each([[14, 'both'], [15, 'left'], [15, 'both']] as const)('keeps the cells of a line that fits (mode %d, %s)', (mode, jc) => {
    const [paragraph] = paragraphLayouts(parse(r('甲乙。丙丁、戊', '<w:lang w:eastAsia="ja-JP"/>'), {
      widthPt: 600, compatibilityMode: mode, eastAsia: 'ja-JP', paragraphProperties: `<w:jc w:val="${jc}"/>`,
      settings: '<w:characterSpacingControl w:val="compressPunctuation"/>', sectionProperties: '<w:textDirection w:val="tbRl"/>',
    }), cjk());
    const advances = paragraph!.lines[0]!.placements.flatMap((placement) =>
      placement.kind === 'text' ? placement.clusters.map((cluster) => cluster.advancePt) : []);
    expect(advances).toEqual(Array(7).fill(expect.closeTo(20, 6)));
  });
});

const table = (rows: number, tblPr: string, gridTwips: number) => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid><w:gridCol w:w="${gridTwips}"/></w:tblGrid>${
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="pct"/></w:tcPr><w:p>${r('x')}</w:p></w:tc></w:tr>`.repeat(rows)}</w:tbl><w:p>${r('after')}</w:p>`;
const pageOf = (body: string, compatibilityMode: number, sections = '') => {
  const model = parseBody(body, `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0"/>${sections}`,
    { compatibilityMode });
  return layoutDocument(model, createLayoutServices(model, { measureContext: canvas() })).pages[0]!.layers.body;
};

describe('WORD_TABLE_PERCENT_WIDTH', () => {
  const width = (pct: number, mode: number, sections = '') => {
    const found = pageOf(table(1, `<w:tblW w:w="${pct * 50}" w:type="pct"/><w:tblCellMar><w:left w:w="200" w:type="dxa"/><w:right w:w="400" w:type="dxa"/></w:tblCellMar>`, 9360), mode, sections)
      .find((block): block is TableLayout => block.kind === 'table')!;
    return found.flowBounds.widthPt;
  };
  it('is a share of the band plus the outer cell margins before mode 15', () => {
    expect(width(100, 14)).toBeCloseTo(468 + 30, 3);
    expect(width(50, 14)).toBeCloseTo((468 + 30) / 2, 3);
    expect(width(100, 15)).toBeCloseTo(468, 3);
  });
  it('is not limited by the container', () => {
    expect(width(110, 15)).toBeCloseTo(468 * 1.1, 3);
    expect(width(110, 14)).toBeCloseTo((468 + 30) * 1.1, 3);
  });
  it('takes the column of a section with two columns', () => {
    expect(width(100, 14, '<w:cols w:num="2" w:space="800"/>')).toBeCloseTo(214 + 30, 3);
  });
});

describe('WORD_TABLE_COMPOUND_BORDER_BAND', () => {
  const after = (value: string, sz: number) => {
    const edge = (name: string) => `<w:${name} w:val="${value}" w:sz="${sz}" w:space="0" w:color="auto"/>`;
    const body = pageOf(table(3, `<w:tblW w:w="5000" w:type="pct"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(edge).join('')}</w:tblBorders>`, 9360), 15);
    return body.find((block): block is ParagraphLayout => block.kind === 'paragraph')!.flowBounds.yPt;
  };
  it('adds the room of every rail and gap to each horizontal rule', () => {
    const single = after('single', 12);
    // Four rules of 1.5 pt: a double is 3 widths thick, a triple 5.
    expect(after('double', 12) - single).toBeCloseTo(4 * 3, 3);
    expect(after('triple', 12) - single).toBeCloseTo(4 * 6, 3);
    expect(after('thinThickSmallGap', 12) - single).toBeCloseTo(4 * 1.5, 3);
  });
});
