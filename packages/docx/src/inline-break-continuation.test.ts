import { beforeAll, describe, expect, it } from 'vitest';
import { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { ParagraphLayout } from './layout/types.js';
import { canvas, initParser } from './test-support/one-paragraph-layout.test-support.js';
import type { DocxDocumentModel } from './types.js';

// WORD_INLINE_BREAK_CONTINUATION: a page or column break after text leaves
// one paragraph. 400pt x 200pt pages with 20pt margins, 10pt text.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const TYPES = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(initParser);

const NUMBERING = `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;

function pages(body: string, columns = '') {
  const parts: ReadonlyArray<readonly [string, string]> = [
    ['word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="8000" w:h="4000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>${columns}</w:sectPr></w:body></w:document>`],
    ['word/numbering.xml', NUMBERING],
    ['word/settings.xml', `<w:settings xmlns:w="${W}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${['numbering', 'settings'].map((name) => `<Relationship Id="${name}" Type="${RELS}/${name}" Target="${name}.xml"/>`).join('')}</Relationships>`],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${RELS}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${TYPES}.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="${TYPES}.numbering+xml"/><Override PartName="/word/settings.xml" ContentType="${TYPES}.settings+xml"/></Types>`],
  ];
  const archive = new DocxArchive(storeZip(new Map(parts.map(([name, xml]) => [name, new TextEncoder().encode(xml)]))));
  let doc: DocxDocumentModel;
  try { doc = JSON.parse(new TextDecoder().decode(archive.parse())) as DocxDocumentModel; } finally { archive.free(); }
  return layoutDocument(doc, createLayoutServices(doc, { measureContext: canvas() }), { currentDateMs: 0 })
    .pages.map((page) => page.layers.body.filter((node): node is ParagraphLayout => node.kind === 'paragraph'));
}

const SPACING = '<w:spacing w:before="480" w:after="240"/>';
const RUN = '<w:rPr><w:sz w:val="20"/></w:rPr>';
const text = (value: string) => `<w:r>${RUN}<w:t>${value}</w:t></w:r>`;
const br = (type = 'page') => `<w:r>${RUN}<w:br w:type="${type}"/></w:r>`;
const p = (content: string, properties = '') => `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;
const firstLine = (node: ParagraphLayout) => node.lines[0]!.bounds;
const words = (node: ParagraphLayout) => node.lines.flatMap((line) => line.placements)
  .map((placement) => (placement.kind === 'text' ? placement.text : '')).join('');
const firstTextX = (node: ParagraphLayout) => {
  const placement = node.lines[0]!.placements.find((entry) => entry.kind === 'text' && entry.role !== 'numbering-marker')!;
  return placement.bounds!.xPt;
};
const edges = (node: ParagraphLayout) => node.borders.map((border) => border.edge).sort();

describe('the text after a break inside a paragraph (WORD_INLINE_BREAK_CONTINUATION)', () => {
  const split = `${text('Before')}${br()}${text('After')}`;

  it('starts at the top of the page without the space before', () => {
    const [first, second] = pages(`${p(text('Plain'))}${p(split, SPACING)}${p(text('Next'))}`);
    expect(words(first![1]!)).toBe('Before');
    expect(words(second![0]!)).toBe('After');
    expect(firstLine(second![0]!).yPt).toBeCloseTo(20, 5);
    // The space after of the source paragraph follows its last piece.
    expect(firstLine(second![1]!).yPt - firstLine(second![0]!).yPt)
      .toBeCloseTo(firstLine(second![0]!).heightPt + 12, 5);
  });

  it('starts at the top of the column', () => {
    const [page] = pages(p(`${text('Before')}${br('column')}${text('After')}`, SPACING), '<w:cols w:num="2" w:space="400"/>');
    expect(page!.map(words)).toEqual(['Before', 'After']);
    expect(firstLine(page![1]!).yPt).toBeCloseTo(20, 5);
  });

  it('starts at the left indent', () => {
    const indented = (indent: string) => firstTextX(pages(p(split, `<w:ind ${indent}/>`))[1]![0]!);
    expect(indented('w:firstLine="720"')).toBeCloseTo(20, 5);
    expect(indented('w:left="720" w:hanging="720"')).toBeCloseTo(56, 5);
  });

  it('repeats no number and keeps the list count', () => {
    const list = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
    const [first, second] = pages(`${p(split, list)}${p(text('Next'), list)}`);
    expect(words(first![0]!)).toBe('1.Before');
    expect(words(second![0]!)).toBe('After');
    expect(firstTextX(second![0]!)).toBeCloseTo(56, 5);
    expect(words(second![1]!)).toBe('2.Next');
  });

  it('leaves the border box open at the cut', () => {
    const box = `<w:pBdr>${['top', 'left', 'bottom', 'right'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="4" w:color="000000"/>`).join('')}</w:pBdr>`;
    const [first, second] = pages(p(split, box + SPACING));
    expect(edges(first![0]!)).toEqual(['left', 'right', 'top']);
    expect(edges(second![0]!)).toEqual(['bottom', 'left', 'right']);
    expect(firstLine(second![0]!).yPt).toBeCloseTo(20, 5);
    // A break that ends the paragraph closes the box before it.
    expect(edges(pages(`${p(text('Before') + br(), box)}${p(text('Next'))}`)[0]![0]!)).toEqual(['bottom', 'left', 'right', 'top']);
  });

  it('starts the next paragraph at the top when the break ends its paragraph', () => {
    const [, second] = pages(`${p(text('Before') + br(), SPACING)}${p(text('Next'), SPACING)}`);
    expect(words(second![0]!)).toBe('Next');
    expect(firstLine(second![0]!).yPt).toBeCloseTo(20, 5);
  });

  it('keeps the first-line properties after a break without text before it', () => {
    const [, second] = pages(`${p(text('Plain'))}${p(br() + text('After'), '<w:ind w:firstLine="720"/>')}`);
    expect(firstTextX(second![0]!)).toBeCloseTo(56, 5);
  });
});

// Line breaks (§17.3.3.1) own one source unit that no line's range holds.
it('keeps the source offsets of a paragraph whose line breaks fall at page ends', () => {
  const lines = Array.from({ length: 40 }, (_, index) => text(`L🙂${String(index).padStart(2, '0')}`));
  const laidOut = pages(p(lines.join(br('textWrapping'))));
  expect(laidOut.length).toBeGreaterThan(2);
  // Five UTF-16 units (one surrogate pair) and the break after them.
  expect(laidOut.flat().flatMap((node) => node.lines.map((line) => line.range)))
    .toEqual(lines.map((_, index) => ({ start: index * 6, end: index * 6 + 5 })));
});
