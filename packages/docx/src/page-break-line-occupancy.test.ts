import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { normalizeInternalDocumentModel, normalizeOwnedInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// WORD_PAGE_BREAK_LINE_OCCUPANCY: a paragraph holding only a page break
// (w:br w:type="page", §17.3.3.1) shares a line with its own paragraph mark,
// and that line needs room like any line. Each case is one class of the
// #2505 Windows Word controls (rounds 8-12: a 200 x 140 pt page with a 100 pt
// band of exact 10 pt lines); the expected pages are Word's. The measure
// context gives an 8 pt font a natural line of 8 pt.

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const para = (text: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const lines = (prefix: string, count: number) => Array.from({ length: count }, (_, i) => para(`${prefix}${String(i + 1).padStart(2, '0')}`)).join('');
const breakPara = (pPr = '', rPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:br w:type="page"/></w:r></w:p>`;
const BREAK = breakPara();
/** Eight lines and an exact 8 pt paragraph: 12 pt of the band left. */
const room12 = `${lines('L', 8)}${para('P8', '<w:spacing w:line="160" w:lineRule="exact"/>')}`;
const AUTO = (line: number) => `<w:spacing w:line="${line}" w:lineRule="auto"/>`;
const sz = (halfPoints: number) => `<w:sz w:val="${halfPoints}"/><w:szCs w:val="${halfPoints}"/>`;
const sectPr = (extra = '') => `<w:sectPr><w:pgSz w:w="4000" w:h="2800"/>
  <w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>${extra}</w:sectPr>`;

type Options = Readonly<{
  mode?: 12 | 14 | 15;
  splitMark?: boolean;
  /** Extra children of the final sectPr (columns, document grid). */
  section?: string;
  styles?: string;
  /** A header part `header1.xml` (relationship id `hdr`) with this body. */
  header?: string;
  /** Normalize through the destructive builder-owned path. */
  owned?: boolean;
}>;

function layout(body: string, { mode, splitMark = false, section = '', styles = '', header, owned = false }: Options = {}) {
  const settings = mode !== undefined || splitMark;
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
      ${settings ? `<Relationship Id="settings" Type="${rel}/settings" Target="settings.xml"/>` : ''}
      ${header !== undefined ? `<Relationship Id="hdr" Type="${rel}/header" Target="header1.xml"/>` : ''}
    </Relationships>`],
    ...(header !== undefined ? [['word/header1.xml', `<w:hdr xmlns:w="${w}">${header}</w:hdr>`] as [string, string]] : []),
    ['word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${rel}"><w:body>${body}${sectPr(section)}</w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr>${sz(16)}</w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr></w:pPrDefault>
    </w:docDefaults>${styles}</w:styles>`],
    ...(settings ? [['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat>
      ${splitMark ? '<w:splitPgBreakAndParaMark/>' : ''}
      ${mode !== undefined ? `<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/>` : ''}
    </w:compat></w:settings>`] as [string, string]] : []),
  ]);
  const wire = JSON.parse(new TextDecoder().decode(parse_docx(bytes)));
  const document = (owned ? normalizeOwnedInternalDocumentModel : normalizeInternalDocumentModel)(wire).document;
  const measureContext = {
    font: '10px serif', letterSpacing: '0px', fontKerning: 'none',
    measureText(this: { font: string }, text: string) {
      const em = Number(/([\d.]+)px/.exec(this.font)?.[1] ?? 10);
      return {
        width: [...text].length * em / 2,
        fontBoundingBoxAscent: em * 0.8, fontBoundingBoxDescent: em * 0.2,
        actualBoundingBoxAscent: em * 0.8, actualBoundingBoxDescent: em * 0.2,
      };
    },
  } as unknown as CanvasRenderingContext2D;
  const services = createLayoutServices(document, { measureContext, allowFootnoteContinuation: true });
  return textsOf(layoutDocument(document, services, { currentDateMs: 0 }).pages);
}

/** The texts laid out on each page, in order. */
function textsOf(pages: ReturnType<typeof layoutDocument>['pages']) {
  return pages.map((page) => {
    const texts: string[] = [];
    JSON.stringify(page.layers.body, (_key, value) => {
      if (value && typeof value === 'object' && value.kind === 'text' && typeof value.text === 'string') texts.push(value.text);
      return value;
    });
    return texts.join(',');
  });
}
const range = (prefix: string, count: number) => Array.from({ length: count }, (_, i) => `${prefix}${String(i + 1).padStart(2, '0')}`).join(',');
const R12 = `${range('L', 8)},P8`;

describe.each([[15], [14], [12], [undefined]] as const)('compatibility mode %s', (mode) => {
  it('moves a break paragraph whose line a full page does not hold, leaving that page empty', () => {
    expect(layout(`${lines('L', 10)}${BREAK}${para('TEXT')}`, { mode })).toEqual([range('L', 10), '', 'TEXT']);
  });

  it('breaks where the flow is when its line fits', () => {
    expect(layout(`${lines('L', 9)}${BREAK}${para('TEXT')}`, { mode })).toEqual([range('L', 9), 'TEXT']);
  });

  it('keeps the break at the start of a page without content', () => {
    expect(layout(`${BREAK}${para('TEXT')}`, { mode })).toEqual(['', 'TEXT']);
  });
});

describe('the height of the break line (r10, r11, r12)', () => {
  it('takes an exact or atLeast height that does not fit', () => {
    for (const spacing of ['<w:spacing w:line="300" w:lineRule="exact"/>', '<w:spacing w:line="300" w:lineRule="atLeast"/>']) {
      expect(layout(`${room12}${breakPara(spacing)}${para('TEXT')}`, { mode: 15 })).toEqual([R12, '', 'TEXT']);
    }
  });

  it('takes the natural line where atLeast asks less', () => {
    expect(layout(`${room12}${breakPara('<w:spacing w:line="100" w:lineRule="atLeast"/>')}${para('TEXT')}`, { mode: 15 }))
      .toEqual([R12, 'TEXT']);
  });

  it('takes the single line of an auto multiple', () => {
    expect(layout(`${room12}${breakPara(AUTO(480))}${para('TEXT')}`, { mode: 15 })).toEqual([R12, 'TEXT']);
    expect(layout(`${lines('L', 10)}${breakPara(AUTO(480))}${para('TEXT')}`, { mode: 15 })).toEqual([range('L', 10), '', 'TEXT']);
  });

  it('sizes the line by the mark, from direct formatting or a style, not by the break run', () => {
    expect(layout(`${room12}${breakPara(`${AUTO(240)}<w:rPr>${sz(40)}</w:rPr>`)}${para('TEXT')}`, { mode: 15 }))
      .toEqual([R12, '', 'TEXT']);
    expect(layout(`${room12}${breakPara(AUTO(240), sz(40))}${para('TEXT')}`, { mode: 15 })).toEqual([R12, 'TEXT']);
    const style = `<w:style w:type="paragraph" w:styleId="BreakMark"><w:name w:val="Break Mark"/><w:pPr>${AUTO(240)}</w:pPr><w:rPr>${sz(40)}</w:rPr></w:style>`;
    expect(layout(`${room12}${breakPara('<w:pStyle w:val="BreakMark"/>')}${para('TEXT')}`, { mode: 15, styles: style }))
      .toEqual([R12, '', 'TEXT']);
  });

  it('needs no room for space before or after, or a border', () => {
    for (const pPr of [
      '<w:spacing w:before="120"/>',
      '<w:spacing w:after="160"/>',
      '<w:pBdr><w:bottom w:val="single" w:sz="24" w:space="4" w:color="000000"/></w:pBdr>',
    ]) {
      expect(layout(`${room12}${breakPara(pPr)}${para('TEXT')}`, { mode: 15 })).toEqual([R12, 'TEXT']);
    }
  });

  it('snaps an auto line to a document grid', () => {
    for (const type of ['lines', 'linesAndChars']) {
      expect(layout(`${room12}${breakPara(AUTO(240))}${para('TEXT')}`, {
        mode: 15, section: `<w:docGrid w:type="${type}" w:linePitch="360" w:charSpace="0"/>`,
      })).toEqual([R12, '', 'TEXT']);
    }
  });
});

const table = (text: string, heightTwips: number) => `<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/><w:tblLayout w:type="fixed"/>
  <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
  </w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="${heightTwips}" w:hRule="exact"/></w:trPr>
  <w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/></w:tcPr>${para(text)}</w:tc></w:tr></w:tbl>`;

describe('the context of the break paragraph (r9, r10, r12)', () => {
  it('needs room after a table row as after text', () => {
    expect(layout(`${table('R1', 1900)}${BREAK}${para('TEXT')}`, { mode: 15 })).toEqual(['R1', '', 'TEXT']);
  });

  it('is unaffected by keepNext, widowControl or shading on the break paragraph', () => {
    for (const pPr of ['<w:keepNext/>', '<w:widowControl/>', '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>']) {
      expect(layout(`${lines('L', 10)}${breakPara(pPr)}${para('TEXT')}`, { mode: 15 })).toEqual([range('L', 10), '', 'TEXT']);
    }
  });

  it('starts a page for pageBreakBefore, holds the line there, then breaks', () => {
    expect(layout(`${room12}${breakPara('<w:pageBreakBefore/>')}${para('TEXT')}`, { mode: 15 })).toEqual([R12, '', 'TEXT']);
  });

  it('moves the line before the section start that stands for its break', () => {
    const ending = `<w:p><w:pPr>${sectPr()}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`;
    for (const mode of [15, undefined] as const) {
      expect(layout(`${lines('L', 10)}${ending}${para('TEXT')}`, { mode })).toEqual([range('L', 10), '', 'TEXT']);
      expect(layout(`${lines('L', 9)}${ending}${para('TEXT')}`, { mode })).toEqual([range('L', 9), 'TEXT']);
    }
  });

  it('moves the line to the next column, and to the next page from the last column', () => {
    const columns = '<w:cols w:num="2" w:space="0"/>';
    expect(layout(`${lines('L', 10)}${BREAK}${para('TEXT')}`, { mode: 15, section: columns })).toEqual([range('L', 10), 'TEXT']);
    expect(layout(`${lines('L', 20)}${BREAK}${para('TEXT')}`, { mode: 15, section: columns })).toEqual([range('L', 20), '', 'TEXT']);
  });
});

describe('a break without its mark on the line (r9, r10)', () => {
  it('takes no line where the mark is hidden or deleted', () => {
    for (const markRPr of ['<w:vanish/>', '<w:del w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"/>']) {
      expect(layout(`${lines('L', 10)}${breakPara(`<w:rPr>${markRPr}</w:rPr>`)}${para('TEXT')}`, { mode: 15 }))
        .toEqual([range('L', 10), 'TEXT']);
    }
  });

  it('takes no line where text follows the break in its paragraph', () => {
    expect(layout(`${lines('L', 10)}<w:p><w:r><w:br w:type="page"/><w:t>TEXT</w:t></w:r></w:p>`, { mode: 15 }))
      .toEqual([range('L', 10), 'TEXT']);
  });

  it('gives the mark a line of its own under splitPgBreakAndParaMark before mode 15 only', () => {
    // Before mode 15 the break needs no room and the mark opens the next
    // page; mode 15 ignores the setting for a paragraph holding only a break.
    const row = table('R1', 1900);
    expect(layout(`${row}${BREAK}${para('TEXT')}`, { splitMark: true })).toEqual(['R1', 'TEXT']);
    expect(layout(`${row}${BREAK}${para('TEXT')}`, { mode: 15, splitMark: true })).toEqual(['R1', '', 'TEXT']);
  });
});

describe('contexts that keep the earlier path', () => {
  it('ignores lastRenderedPageBreak in the break paragraph', () => {
    expect(layout(`${lines('L', 10)}<w:p><w:r><w:lastRenderedPageBreak/><w:br w:type="page"/></w:r></w:p>${para('TEXT')}`, { mode: 15 }))
      .toEqual([range('L', 10), '', 'TEXT']);
  });

  it('keeps one transition for a page break before a page-advancing section start', () => {
    // The break paragraph ends a section that started continuous; the next
    // (final) section starts on a new page, which advances the page again.
    const ending = `<w:p><w:pPr>${sectPr('<w:type w:val="continuous"/>')}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`;
    expect(layout(`${lines('L', 10)}${ending}${para('TEXT')}`, { mode: 15 })).toEqual([range('L', 10), '', 'TEXT']);
    expect(layout(`${lines('L', 9)}${ending}${para('TEXT')}`, { mode: 15 })).toEqual([range('L', 9), '', 'TEXT']);
  });

  it('folds pageBreakBefore into the break in a vertical section, as before', () => {
    const vertical = '<w:textDirection w:val="tbRl"/>';
    const body = `${para('A')}${breakPara('<w:pageBreakBefore/>')}${para('B')}`;
    expect(layout(body, { mode: 15, section: vertical })).toEqual(['A', 'B']);
    expect(layout(body, { mode: 15 })).toEqual(['A', '', 'B']);
  });
});

describe('normalization ownership', () => {
  it('keeps the line of a section start whose header normalization copies the marker', () => {
    const ending = `<w:p><w:pPr>${sectPr('<w:headerReference w:type="default" r:id="hdr"/>')}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`;
    const body = `${lines('L', 10)}${ending}${para('TEXT')}`;
    // A tracked insertion gives the header paragraph run revisions, which
    // normalization moves out, so the non-owned path copies the marker.
    const header = '<w:p><w:ins w:id="9" w:author="a" w:date="2026-01-01T00:00:00Z"><w:r><w:t>H</w:t></w:r></w:ins></w:p>';
    const expected = [range('L', 10), '', 'TEXT'];
    expect(layout(body, { mode: 15, header })).toEqual(expected);
    expect(layout(body, { mode: 15, header, owned: true })).toEqual(expected);
  });
});
