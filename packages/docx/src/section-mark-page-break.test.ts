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

function documentOf(body: string, { mode, split }: Settings, final = sect()) {
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s" Type="${rel}/settings" Target="settings.xml"/></Relationships>`],
    ['word/settings.xml', `<w:settings xmlns:w="${w}"><w:compat>${split ? '<w:splitPgBreakAndParaMark/>' : ''}`
      + `${mode === undefined ? '' : `<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/>`}</w:compat></w:settings>`],
    ['word/document.xml', `<w:document xmlns:w="${w}"><w:body>${body}${final}</w:body></w:document>`],
  ]);
  return normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes)))).document;
}

function layoutPages(body: string, settings: Settings, final = sect()) {
  const document = documentOf(body, settings, final);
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
  // The mark is alone only where the source holds nothing else: what these
  // elements stand for never decides it (Word was measured for the first six
  // and for hidden text, a tab, a line break and white space).
  const field = (code: string) => '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    + `<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const HINT = '<w:r><w:lastRenderedPageBreak/></w:r>';
  const HIDDEN = '<w:r><w:rPr><w:vanish/></w:rPr><w:t>h</w:t></w:r>';
  const COMMENT = '<w:r><w:commentReference w:id="1"/></w:r>';
  const EMPTY: readonly (readonly [string, string])[] = [
    ['an empty run', '<w:r/>'],
    ['a run with only properties', '<w:r><w:rPr><w:b/></w:rPr></w:r>'],
    ['a bookmark', BOOKMARK],
    ['a layout-cache hint', HINT],
    ['a proofing mark', '<w:proofErr w:type="spellStart"/><w:proofErr w:type="spellEnd"/>'],
    ['a permission range', '<w:permStart w:id="1" w:edGrp="everyone"/><w:permEnd w:id="1"/>'],
    ['a bookmark, a hint and an empty run', `${BOOKMARK}${HINT}<w:r/>`],
  ];
  const CONTENT: readonly (readonly [string, string])[] = [
    ['a preserved space', run(' ')],
    ['a no-break space', run('\u00a0')],
    ['a tab', '<w:r><w:tab/></w:r>'],
    ['a line break', '<w:r><w:br/></w:r>'],
    ['hidden text', HIDDEN],
    ['hidden text behind a hint', HINT + HIDDEN],
    ['a comment reference', COMMENT],
    ['a comment reference behind a hint', HINT + COMMENT],
    ['a comment range', '<w:commentRangeStart w:id="1"/><w:commentRangeEnd w:id="1"/>'],
    ['a footnote reference', '<w:r><w:footnoteReference w:id="2"/></w:r>'],
    ['an XE field', field('XE "index"')],
    ['a TC field', field('TC "entry"')],
    ['a SET field', field('SET x "1"')],
    ['a simple field', '<w:fldSimple w:instr=" XE &quot;index&quot; "/>'],
    ['a content control', '<w:sdt><w:sdtContent><w:r/></w:sdtContent></w:sdt>'],
    ['a smart tag', '<w:smartTag w:element="e" w:uri="urn:x"><w:r/></w:smartTag>'],
    ['an inserted run', '<w:ins w:id="3" w:author="a"><w:r/></w:ins>'],
    ['a deleted run', '<w:del w:id="3" w:author="a"><w:r><w:delText>d</w:delText></w:r></w:del>'],
    ['a drawing', '<w:r><w:drawing/></w:r>'],
    ['an ignorable element', '<x:mark xmlns:x="urn:x" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x"/>'],
    ['an unknown run child', '<w:r><w:unknownContent/></w:r>'],
  ];
  const cases = [...EMPTY.map(([name, xml]) => [name, xml, false] as const), ...CONTENT.map(([name, xml]) => [name, xml, true] as const)];
  it.each(cases)('decides by the source for %s after the break and in the mark\'s paragraph', (_name, xml, keeps) => {
    for (const mode of [undefined, 14, 15]) {
      const count = (body: string) => layoutPages(body, { mode }).length;
      const expected = keeps ? 3 : 2;
      expect(count(`${para(run('A') + br + xml)}${mark()}${B}`), 'after the break').toBe(expected);
      expect(count(`${mark('', run('A') + br + xml)}${B}`), 'after the break of the section-ending paragraph').toBe(expected);
      expect(count(`${A}${mark('', xml)}${B}`), 'in the mark\'s paragraph').toBe(expected);
    }
  });

  it('judges what follows the last page break only', () => {
    expect(pages(`${para(run('A') + HIDDEN + COMMENT + br)}${mark()}${B}`, { mode: 15 })).toEqual(['A', 'B']);
    expect(pages(`${para(run('A') + br)}${mark('', br)}${B}`, { mode: 15 })).toEqual(['A', '', 'B']);
  });

  it('keeps the page for a mark in an unmeasured compatibility mode', () => {
    expect(pages(`${A}${mark()}${B}`, { mode: 11 })).toEqual(['A', '', 'B']);
  });

  it('keeps the anchors of a page-break paragraph whose mark is split in mode 15', () => {
    const broken = para('<w:bookmarkStart w:id="2" w:name="dest"/><w:commentRangeStart w:id="1"/>'
      + `${br}<w:commentRangeEnd w:id="1"/>${COMMENT}<w:bookmarkEnd w:id="2"/>`);
    const body = `${para(run('A'))}${broken}${B}`;
    const settings = { mode: 15, split: true };
    expect(layoutPages(body, settings).map((page) => page.bookmarkStarts.map((start) => start.name))).toEqual([[], ['dest']]);
    expect(JSON.stringify(documentOf(body, settings).body)).toContain('"commentMarks":[{');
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
