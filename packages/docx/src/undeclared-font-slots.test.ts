import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type { ParagraphLayout } from './layout/types.js';

// Document defaults that name no font (an empty w:rPr, as some producers write
// it): Latin text is Times New Roman, East Asian text is not. Its glyphs come
// from a fallback font, whose line must not shrink to that of Times New Roman.

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

/** Times New Roman has a font box of 1.1 em, every other font one of 1.4 em. */
const context = {
  font: '10px serif', letterSpacing: '0px', fontKerning: 'none',
  measureText: (text: string) => {
    const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(context.font)?.[1] ?? '10');
    const ascent = context.font.includes('Times New Roman') ? 0.9 : 1.2;
    return {
      width: [...text].length * px,
      fontBoundingBoxAscent: px * ascent, fontBoundingBoxDescent: px * 0.2,
      actualBoundingBoxAscent: px * ascent, actualBoundingBoxDescent: px * 0.2,
    };
  },
} as unknown as CanvasRenderingContext2D;

/** The height of the first line of each paragraph, and whether it is drawn in
 * Times New Roman. */
function lines(defaults: string, body: string) {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const parts = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + `<Override PartName="/word/document.xml" ContentType="${TYPE}document.main+xml"/>`
      + `<Override PartName="/word/styles.xml" ContentType="${TYPE}styles+xml"/></Types>`,
    '_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="d" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/></Relationships>`,
    'word/styles.xml': `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr>${defaults}</w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
    'word/document.xml': `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
  };
  const archive = new DocxArchive(storeZip(new Map(Object.entries(parts)
    .map(([name, xml]) => [name, new TextEncoder().encode(xml)]))));
  try {
    const model = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
    const services = createLayoutServices(model, { measureContext: context });
    return layoutDocument(model, services, { currentDateMs: 0 }).pages[0]!.layers.body
      .filter((node): node is ParagraphLayout => node.kind === 'paragraph')
      .map((paragraph) => ({ height: paragraph.lines[0]!.advancePt,
        serif: paragraph.lines[0]!.placements.some((placement) =>
          placement.kind === 'text' && placement.fontRoute.familyList.includes('Times New Roman')) }));
  } finally {
    archive.free();
  }
}
const paragraph = (text: string, fonts = '') =>
  `<w:p><w:r><w:rPr>${fonts}<w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;

describe('text under document defaults without fonts', () => {
  it('is Times New Roman in the Latin slots only', () => {
    const [latin, eastAsian, own, latinDeclared] = lines('', paragraph('Hxg') + paragraph('漢字かな')
      + paragraph('漢字かな', '<w:rFonts w:eastAsia="Own"/>') + paragraph('漢字かな', '<w:rFonts w:ascii="Own"/>'));
    expect(latin).toEqual({ height: 11, serif: true });
    expect(eastAsian).toEqual({ height: 14, serif: false });
    expect(own).toEqual({ height: 14, serif: false });
    expect(latinDeclared).toEqual(eastAsian);
  });
});
