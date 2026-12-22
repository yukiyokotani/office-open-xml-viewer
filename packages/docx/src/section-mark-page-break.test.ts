import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// WORD_SECTION_MARK_PAGE_BREAK: a page break before a section-ending paragraph
// that is only its mark. Every shape is one of the #2545 Windows Word
// controls; the expected pages are Word's.

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const br = '<w:r><w:br w:type="page"/></w:r>';
const para = (content: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${content}</w:p>`;
const PAGE = '<w:pgSz w:w="4000" w:h="2800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>';
const sect = (type = '', extra = '') => `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ''}${PAGE}${extra}</w:sectPr>`;
const mark = (pPr = '', content = '') => para(content, `${pPr}${sect()}`);
const TABLE = '<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>'
  + `${para(run('T'))}</w:tc></w:tr></w:tbl>`;

type Settings = Readonly<{ mode?: number; split?: boolean }>;

function layoutPages(body: string, { mode, split }: Settings, final = sect()) {
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s" Type="${rel}/settings" Target="settings.xml"/></Relationships>`],
    ['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat>${split ? '<w:splitPgBreakAndParaMark/>' : ''}`
      + `${mode === undefined ? '' : `<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/>`}</w:compat></w:settings>`],
    ['word/document.xml', `<w:document xmlns:w="${w}"><w:body>${body}${final}</w:body></w:document>`],
  ]);
  const document = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes)))).document;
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
  return layoutDocument(document, createLayoutServices(document, { measureContext }), { currentDateMs: 0 }).pages;
}

function pages(body: string, settings: Settings, final = sect()): string[] {
  return layoutPages(body, settings, final).map((page) => {
    const texts: string[] = [];
    JSON.stringify(page.layers.body, (_key, value) => {
      if (value && typeof value === 'object' && value.kind === 'text' && typeof value.text === 'string') texts.push(value.text);
      return value;
    });
    return texts.join('');
  });
}

const BOOKMARK = '<w:bookmarkStart w:id="1" w:name="b"/><w:bookmarkEnd w:id="1"/>';
const A = para(run('A') + br);
const B = para(run('B'));
type Shape = readonly [shape: string, body: string, pages: readonly string[], splitMarkPages: readonly string[], finalSection: string];
/** Word's pages, without and with splitPgBreakAndParaMark (the break then keeps its own mark). */
const SHAPES: readonly Shape[] = ([
  ['no page break', `${para(run('A'))}${mark()}${B}`, ['A', 'B'], ['A', 'B']],
  ['a break ending the paragraph before', `${A}${mark()}${B}`, ['A', 'B'], ['A', '', 'B']],
  ['a break alone in the paragraph before', `${para(run('A'))}${para(br)}${mark()}${B}`, ['A', 'B'], ['A', '', 'B']],
  ['text after the break', `${para(run('A') + br + run('C'))}${mark()}${B}`, ['A', 'C', 'B'], ['A', 'C', 'B']],
  ['text in the section-ending paragraph', `${A}${mark('', run('T'))}${B}`, ['A', 'T', 'B'], ['A', 'T', 'B']],
  ['one space in the section-ending paragraph', `${A}${mark('', run(' '))}${B}`, ['A', ' ', 'B'], ['A', ' ', 'B']],
  ['an empty paragraph between them', `${A}${para('')}${mark()}${B}`, ['A', '', 'B'], ['A', '', 'B']],
  ['two breaks', `${para(run('A') + br + br)}${mark()}${B}`, ['A', '', 'B'], ['A', '', '', 'B']],
  ['space before on the mark', `${A}${mark('<w:spacing w:before="240"/>')}${B}`, ['A', 'B'], ['A', '', 'B']],
  ['a border on the mark', `${A}${mark('<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="auto"/></w:pBdr>')}${B}`, ['A', 'B'], ['A', '', 'B']],
  ['a bookmark on the mark', `${A}${mark('', BOOKMARK)}${B}`, ['A', 'B'], ['A', '', 'B']],
  ['a break ending the section-ending paragraph', `${mark('', run('A') + br)}${B}`, ['A', 'B'], ['A', '', 'B']],
  ['a break alone in the section-ending paragraph', `${para(run('A'))}${mark('', br)}${B}`, ['A', 'B'], ['A', '', 'B']],
  ['pageBreakBefore on the mark', `${para(run('A'))}${mark('<w:pageBreakBefore/>')}${B}`, ['A', 'B'], ['A', 'B']],
  ['a table opening the next section', `${A}${mark()}${TABLE}${B}`, ['A', 'TB'], ['A', '', 'TB']],
  ['a continuous next section', `${A}${mark()}${B}`, ['A', 'B'], ['A', 'B'], sect('continuous')],
  ['an evenPage next section', `${A}${para('', sect('', '<w:pgNumType w:start="1"/>'))}${B}`, ['A', 'B'], ['A', '', '', 'B'], sect('evenPage')],
  ['a table before the mark', `${A}${TABLE}${mark()}${B}`, ['A', 'T', 'B'], ['A', 'T', 'B']],
] as readonly (readonly [string, string, readonly string[], readonly string[], string?])[])
  .map(([shape, body, plain, split, final = sect()]) => [shape, body, plain, split, final]);

describe('page break before an empty section-ending paragraph', () => {
  for (const mode of [undefined, 12, 14, 15]) {
    it.each(SHAPES)(`gives Word's pages for %s in compatibility mode ${mode ?? 'none'}`, (_shape, body, plain, _split, final) => {
      expect(pages(body, { mode }, final)).toEqual(plain);
    });
  }
  for (const mode of [undefined, 12, 14]) {
    it.each(SHAPES)(`keeps the split mark's page for %s in compatibility mode ${mode ?? 'none'}`, (_shape, body, _plain, split, final) => {
      expect(pages(body, { mode, split: true }, final)).toEqual(split);
    });
  }
  const HIDDEN = '<w:r><w:rPr><w:vanish/></w:rPr><w:t>h</w:t></w:r>';
  it.each([
    ['a preserved space', run(' '), true],
    ['a preserved space in the run of the break', '', true, '<w:r><w:br w:type="page"/><w:t xml:space="preserve"> </w:t></w:r>'],
    ['a preserved space behind a layout-cache hint', `<w:r><w:lastRenderedPageBreak/><w:t xml:space="preserve"> </w:t></w:r>`, true],
    ['a tab', '<w:r><w:tab/></w:r>', true],
    ['a no-break space', run('\u00a0'), true],
    ['a line break', '<w:r><w:br/></w:r>', false],
    ['an empty run', '<w:r/>', false],
    ['a bookmark', BOOKMARK, false],
    ['hidden text', HIDDEN, false],
  ])('gives what follows the break, %s, its page only where it takes room', (_content, after, keeps, breakRun = br) => {
    const expected = keeps ? ['A', '', 'B'] : ['A', 'B'];
    const visible = (settings: Settings, body: string) => pages(body, settings).map((text) => text.trim());
    for (const mode of [undefined, 12, 14, 15]) {
      expect(visible({ mode }, `${para(run('A') + breakRun + after)}${mark()}${B}`)).toEqual(expected);
      expect(visible({ mode }, `${para(run('A'))}${para(breakRun + after)}${mark()}${B}`)).toEqual(expected);
      expect(visible({ mode }, `${mark('', run('A') + breakRun + after)}${B}`)).toEqual(expected);
    }
  });

  it.each([
    ['hidden text', HIDDEN, true],
    ['a tab', '<w:r><w:tab/></w:r>', true],
    ['an empty run', '<w:r/>', false],
  ])('gives a section-ending paragraph that holds %s its page only where that is content', (_content, content, keeps) => {
    for (const mode of [undefined, 12, 14, 15]) {
      expect(pages(`${A}${mark('', content)}${B}`, { mode }).map((text) => text.trim()))
        .toEqual(keeps ? ['A', '', 'B'] : ['A', 'B']);
    }
  });

  it('gives white space after a break a line of its own above the next paragraph', () => {
    const top = (after: string) => layoutPages(`${para(run('A') + br + after)}${B}`, { mode: 15 })[1]!
      .layers.body.at(-1)!.flowBounds.yPt;
    const line = layoutPages(`${para('')}${B}`, { mode: 15 })[0]!.layers.body.at(-1)!.flowBounds.yPt - 20;
    expect(top(run(' ')) - top('')).toBeCloseTo(line);
    expect(top('<w:r><w:tab/></w:r>') - top('')).toBeCloseTo(line);
    expect(top('<w:r><w:br/></w:r>')).toBe(top(''));
  });

  it.each([
    ['a mark after a page break', `${A}${mark('', BOOKMARK)}`, sect(), 1],
    ['a mark with pageBreakBefore', `${para(run('A'))}${mark('<w:pageBreakBefore/>', BOOKMARK)}`, sect(), 1],
    ['a mark before an evenPage section', `${A}${mark('', BOOKMARK)}`, sect('evenPage'), 1],
    ['a mark before an oddPage section', `${A}${A}${mark('', BOOKMARK)}`, sect('oddPage'), 2],
    ['a mark before a continuous section', `${para(run('A'))}${mark('', BOOKMARK)}`, sect('continuous'), 0],
  ])('resolves the bookmark of %s to the page the section starts on', (_shape, before, final, page) => {
    for (const opening of [B, `${TABLE}${B}`]) {
      const bookmarks = layoutPages(`${before}${opening}${A}${B}`, { mode: 15 }, final)
        .map((laidOut) => laidOut.bookmarkStarts.map((start) => start.name));
      expect(bookmarks.flatMap((names, index) => names.map((name) => [name, index]))).toEqual([['b', page]]);
    }
  });

  it('moves the line of a break that a full page does not hold before the section starts', () => {
    // word-page-break-line-occupancy: the break breaks on the page that holds
    // its line, and the section starts after that page.
    const lines = (count: number) => Array.from({ length: count }, () => para(run('L'), '<w:spacing w:line="200" w:lineRule="exact"/>')).join('');
    const breakLine = para(br, '<w:spacing w:line="200" w:lineRule="exact"/>');
    expect(pages(`${lines(9)}${breakLine}${mark()}${B}`, { mode: 15 })).toEqual(['L'.repeat(9), 'B']);
    expect(pages(`${lines(10)}${breakLine}${mark()}${B}`, { mode: 15 })).toEqual(['L'.repeat(10), '', 'B']);
  });

  it('keeps a page opened by a break when the document ends in its last paragraph', () => {
    expect(pages(`${A}${para('')}`, { mode: 14 })).toEqual(['A', '']);
  });
});
